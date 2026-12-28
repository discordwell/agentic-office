// The tables of contents of a file a call has written, brought to its headings and captions in a session of their own,
// as the command brings them (cli/contents.ts). No layout is made here, so an entry keeps the page number it had where
// the caller gives no pages.
import type { RefusalReason } from "@agentic-office/contracts";
import { contentsBefore, updateContents } from "@agentic-office/service/ao";
import { contentsHeld, contentsLists, contentsMissed, contentsSettled, pageLabels, savePackage, viewOf } from "@agentic-office/service/core";
import type { AnchorId, AnchorMap, CallId, ContentsHeld } from "@agentic-office/types";
import { openedFile, type WordFile } from "./file.ts";
import { elementOf } from "./file-lines.ts";
import type { Laid, Layout } from "./layout.ts";
import { pageAt, paragraphsBy, type AskedRefresh } from "./objects/refresh.ts";
import { openSession, type Writing } from "./session.ts";
import type { Note } from "./types.ts";

type Places = readonly Pick<AnchorMap["entries"][number], "scope" | "path">[];
export interface Brought {
  /** Some of the lists changed. */
  readonly updated: boolean;
  readonly bytes: Uint8Array;
  /** `map`, with each block's place in the file as it is now. */
  readonly map: AnchorMap;
  readonly wrote: Places;
  /** Of each list, in their order: why ao does not bring it up to date, and where the headings are whose pages are not known. */
  readonly lists: readonly { readonly left: string | null; readonly unknown: Places }[];
}

/** The lists cannot be written; `reason`: the engine's, null where the file with them would not pass its checks. */
export interface NotBrought {
  readonly updated: null;
  readonly reason: RefusalReason | null;
}

const placeOf = ({ scope, path }: Places[number]): string => `${scope}|${path.join(".")}`;

/**
 * `given`: the file the call was given, `written`: with its edits, its blocks as `map` names them. `pages`: what an edit
 * that asks for this knows of them. Null: nothing to do.
 */
export async function contentsBrought(
  given: Uint8Array,
  written: WordFile,
  map: AnchorMap,
  writing: Writing,
  pages: AskedRefresh["pages"],
): Promise<Brought | NotBrought | null> {
  const { held } = contentsBefore(given);
  if (held.length === 0) return null;
  const s = await openSession(written, writing);
  const names = new Map((await s.anchors()).entries.map((e) => [placeOf(e), e.anchor] as const));
  const { drawn, lists } = pagesKnown(written, held, map, names, pages);
  const { outcome, wrote, reason } = await updateContents(s.doc, s.file, held, drawn, "contents" as CallId);
  const { documents } = await s.doc.closeTurn("end_of_turn");
  if (outcome === "refused" || documents.some((d) => d.applied === "failed_checks")) return { updated: null, reason };
  const now = new Map((await s.anchors()).entries.map((e) => [e.anchor, e] as const));
  const at = (anchor: AnchorId | undefined): AnchorMap["entries"] => {
    const e = anchor === undefined ? undefined : now.get(anchor);
    return e === undefined ? [] : [e];
  };
  const entries = map.entries.flatMap((e) => at(names.get(placeOf(e))).map((x) => ({ ...x, anchor: e.anchor })));
  const known = lists.map(({ left, unknown }) => pages !== null && left === null && unknown.length === 0);
  const bytes = outcome === "updated" && !writing.tracked ? settled(s.bytes(), held, known) : s.bytes();
  return { updated: outcome === "updated", bytes, map: { ...map, entries }, wrote: wrote.flatMap(at), lists: lists.map((l) => ({ ...l, unknown: l.unknown.flatMap(at) })) };
}

/** The page of each block of the body, as far as `pages` prove it, and of each list the headings whose numbers they leave open. */
function pagesKnown(file: WordFile, held: readonly ContentsHeld[], map: AnchorMap, names: ReadonlyMap<string, AnchorId>, pages: AskedRefresh["pages"]) {
  const all = contentsLists(file.doc, held);
  const view = viewOf(file.doc);
  const body = view.stories.find((x) => x.scope === "body")?.blocks ?? [];
  const n = view.wdoc.stories.find((x) => x.scope === "body")?.named;
  const anchors = body.map((b) => names.get(placeOf({ scope: "body", path: b.path })));
  const list = (unknown: (block: number) => boolean) =>
    all.map(({ left, paged }) => ({ left, unknown: left !== null ? [] : [...new Set(paged.filter((h) => unknown(h.block)).map((h) => h.block))].map((k) => anchors[k]) }));
  if (pages === null || n === undefined) return { drawn: null, lists: list(() => true) };
  const byPlace = new Map(body.map((b) => [placeOf({ scope: "body", path: b.path }), elementOf(b)] as const));
  const places = new Map<string, string>(map.entries.map((e) => [e.anchor, placeOf(e)]));
  const inside = paragraphsBy(file.doc);
  const page = pageAt([...pages].flatMap(([name, on]) => [byPlace.get(places.get(name) ?? "") ?? inside.get(name)].flatMap((at) => (at === undefined ? [] : [[at, on] as const]))));
  // Several headings in one content control are written with one page: the control's.
  const headings = Map.groupBy(all.flatMap((l) => l.paged), (h) => h.block);
  const drawn = new Map<AnchorId, number | null>();
  body.forEach((b, k) => {
    const some = new Set((headings.get(k)?.map((h) => h.at) ?? [elementOf(b)]).map(page));
    const [one = null] = some;
    const anchor = anchors[k];
    if (anchor !== undefined) drawn.set(anchor, some.size === 1 ? one : null);
  });
  const labels = pageLabels(n, body, anchors, drawn);
  return { drawn, lists: list((k) => typeof labels[k] !== "string") };
}

/** The lists whose numbers are all known ask Word no more to bring them up to date when it opens the file. */
function settled(bytes: Uint8Array, held: readonly ContentsHeld[], known: readonly boolean[]): Uint8Array {
  const open = openedFile(bytes);
  if (!open.ok) return bytes;
  const { doc } = open.file;
  const done = contentsSettled(doc, contentsLists(doc, held).filter((_, k) => known[k] === true).map((l) => l.at));
  return done === doc ? bytes : savePackage(done);
}

/** The body's line that shows the element at this token. */
export const bodyLine = ({ lines }: Layout, at: number): string | null =>
  lines.findLast((l) => l.scope === "body" && l.el >= 0 && l.el <= at)?.line ?? null;

const CONTENTS = /⟦(?:field TOC|table of contents)/u;

/** The lines that the lists brought up to date may have changed: what they wrote, and each control round one, whose line says no words of it. */
export const linesBrought = ({ wrote }: Pick<Brought, "wrote">, after: Layout): Laid[] => [
  ...wrote.flatMap((e) => after.lineAt(e.scope, e.path) ?? []),
  ...after.lines.filter((l) => l.kind === "opaque" && CONTENTS.test(l.text)),
];

/** How many lines a note names. */
const NAMED = 20;

/** What an edit that brings the lists up to date leaves open: a list that ao does not write, and numbers nobody gave. */
export function refreshNotes({ lists }: Pick<Brought, "lists">, pages: AskedRefresh["pages"], after: Layout): Note[] {
  const at = contentsLists(after.doc, contentsHeld(after.doc)).map((l) => bodyLine(after, l.at));
  return lists.flatMap(({ left, unknown }, k): Note[] => {
    const line = at[k] ?? null;
    if (left !== null) return [{ code: "contents_left", line, said: `This list was left as it is: ${left}. F9 in Word brings it up to date.` }];
    const lines = [...new Set(unknown.flatMap((p) => after.lineAt(p.scope, p.path)?.line ?? []))];
    if (lines.length === 0) return [];
    const some = `${lines.slice(0, NAMED).join(", ")}${lines.length > NAMED ? ` and ${lines.length - NAMED} more` : ""}`;
    const why = pages === null ? "No `pages` were given" : `\`pages\` does not say on which page these lines are, or how their section counts its pages: ${some}`;
    return [{ code: "pages_unknown", line, said: `${why}. Their entries in this list keep the numbers they had, which may be true no more, and a new one shows none: F9 in Word fills them in.` }];
  });
}

/** The lists of the file given that no longer show what they list, for a heading or a caption that changed. */
export function contentsLeft(before: Layout, after: Layout): Note[] {
  if (before.doc === after.doc || !before.lines.some((l) => CONTENTS.test(l.text))) return [];
  return contentsMissed(before.doc, after.doc).map(({ at, captions, left }) => {
    const line = bodyLine(after, at);
    const [what, list] = captions === null ? ["heading", "contents"] : ["caption", "captions"];
    const how = left === null ? ", and so does `onlyAsked: false`" : ` (ao does not: ${left})`;
    return { code: "contents_left", line, said: `A ${what} that this list of ${list} takes in changed, and the list was left as it is: F9 in Word brings it up to date${how}.` };
  });
}
