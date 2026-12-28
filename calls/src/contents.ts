// The tables of contents of a file a call has written, brought to its headings and captions in a session of their own,
// as the command brings them (cli/contents.ts). No layout is made here, so an entry keeps the page number it had.
import { contentsBefore, updateContents } from "@agentic-office/service/ao";
import { contentsMissed } from "@agentic-office/service/core";
import type { AnchorId, AnchorMap, CallId } from "@agentic-office/types";
import type { WordFile } from "./file.ts";
import type { Laid, Layout } from "./layout.ts";
import { openSession, type Writing } from "./session.ts";
import type { Note } from "./types.ts";

export interface Brought {
  readonly bytes: Uint8Array;
  /** `map`, with each block's place in the file as it is now. */
  readonly map: AnchorMap;
  readonly wrote: readonly Pick<AnchorMap["entries"][number], "scope" | "path">[];
}

const placeOf = ({ scope, path }: Brought["wrote"][number]): string => `${scope}|${path.join(".")}`;

/** `given`: the file the call was given, `written`: with its edits, its blocks as `map` names them. Null: nothing to do. */
export async function contentsBrought(
  given: Uint8Array,
  written: WordFile,
  map: AnchorMap,
  writing: Writing,
): Promise<Brought | null> {
  const { held } = contentsBefore(given);
  if (held.length === 0) return null;
  const s = await openSession(written, writing);
  const names = new Map((await s.anchors()).entries.map((e) => [placeOf(e), e.anchor] as const));
  const { outcome, wrote } = await updateContents(s.doc, s.file, held, null, "contents" as CallId);
  const { documents } = await s.doc.closeTurn("end_of_turn");
  if (outcome !== "updated" || documents.some((d) => d.applied === "failed_checks")) return null;
  const now = new Map((await s.anchors()).entries.map((e) => [e.anchor, e] as const));
  const at = (anchor: AnchorId | undefined): AnchorMap["entries"] => {
    const e = anchor === undefined ? undefined : now.get(anchor);
    return e === undefined ? [] : [e];
  };
  const entries = map.entries.flatMap((e) => at(names.get(placeOf(e))).map((x) => ({ ...x, anchor: e.anchor })));
  return { bytes: s.bytes(), map: { ...map, entries }, wrote: wrote.flatMap(at) };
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
