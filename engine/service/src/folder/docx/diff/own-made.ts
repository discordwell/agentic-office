// A section's own header or footer asked on its line in body.md, own footer, and that story's words written in
// header-footer.md in the same save: the lines are what the section's own shows. Own alone copies the story the section
// showed (core/ops/section-own.ts), whose paragraphs no line of this save can name, so the save makes the story new
// with the lines' words instead (made.ts), as it does for a section that shows none, and the line's own asks no copy.
// A section that shows the story through breaks still pending takes the story itself back, and the breaks its copy
// (core/ops/section-handed.ts): the words written for the section are then that story's own lines, reworded (ownShown).
import type { FolderChange, FolderLine } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, HeadersAndFooters, SetSection } from "@agentic-office/types";
import { asItWas, type BaseView } from "./base.ts";
import { HEADER_FOOTER_FILE } from "../parse/file.ts";
import type { Collect } from "./collect.ts";
import { placementOf, shownOn } from "./placements.ts";
import { changedSetup, readSetupWords } from "./section-words.ts";
import { endOfBase, isEndLine, isSectionLine } from "./sections.ts";

type Block = Extract<FolderLine, { kind: "block" }>;
type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Story = "header" | "footer";
const STORIES: readonly Story[] = ["header", "footer"];
const asks = (own: HeadersAndFooters | undefined, which: Story): boolean =>
  own === true || own === which;

/**
 * Each section of the base whose line in body.md asks for its own header or footer anew, as "2 footer"; none when the
 * save makes a section break, which numbers the sections after it anew.
 */
export function ownAsked(
  view: BaseView,
  now: Lines,
): ReadonlySet<string> {
  // A section's line in a file the agent wrote nothing in asks for nothing.
  const body = (view.files.get("body") ?? []).flatMap((f) => (asItWas(view, f.path, now.get(f.path)) ? [] : (now.get(f.path) ?? [])));
  const out = new Set<string>();
  if (body.length === 0 || body.some((l) => isSectionLine(l) && l.anchor === "new")) return out;
  const ask = (n: number, line: FolderLine | undefined, was: FolderLine | undefined): void => {
    if (line?.kind !== "fixed" || was?.kind !== "fixed") return;
    const before = readSetupWords(was.meta ?? []).words;
    const own = changedSetup(before, readSetupWords(line.meta ?? []).words).own;
    for (const which of STORIES) if (asks(own, which)) out.add(`${n} ${which}`);
  };
  const marks = (view.groups.get("body") ?? []).filter((b) => b.block.kind === "section_mark");
  const by = new Map(body.flatMap((l) => (l.kind === "attach" ? [] : [[l.anchor, l] as const])).reverse());
  marks.forEach((m, i) => ask(i + 1, by.get(m.anchor), m.line));
  ask(marks.length + 1, body.find(isEndLine), endOfBase(view)?.line);
  return out;
}

const bare = (l: FolderLine): string => JSON.stringify({ ...l, at: null });
/** The pages a header or footer is for, as a line's placement names them before its kind. */
const PAGES = ["", "first-page ", "even-page "];

/**
 * The save's lines with, in header-footer.md, each header or footer a section asks its own of (`owning`) and shows
 * through breaks that are all pending insertions: the lines written for the section stand for the story's own, the
 * first for the first; and which of `owning` those are. Left where a line the section takes is edited too, as those
 * are the words of the sections before, and where the story holds a table.
 */
export function ownShown(
  view: BaseView,
  now: Lines,
  owning: ReadonlySet<string>,
): { readonly now: Lines; readonly shown: ReadonlySet<string> } {
  if (owning.size === 0) return { now, shown: new Set() };
  const base = (view.groups.get(HEADER_FOOTER_FILE) ?? []).map((b) => b.line);
  const pending = (view.groups.get("body") ?? []).flatMap(({ block }) =>
    block.kind === "section_mark"
      ? [(block.pending ?? []).some((p) => p.kind === "para_mark_insertion")]
      : [],
  );
  const lines = now.get(HEADER_FOOTER_FILE) ?? [];
  const asWere = new Set(lines.map(bare));
  let out = lines;
  const reworded = new Set<string>();
  for (const own of owning) {
    const [section = "", which = ""] = own.split(" ");
    const n = Number(section);
    const shown = base.filter((l) => shownOn(l, which).includes(n));
    const breaks = pending.slice((shownOn(shown[0], which)[0] ?? n) - 1, n - 1);
    const typed = out.filter(
      (l): l is Block =>
        l.kind === "block" && l.anchor === "new" && placementOf(l.meta) === `section ${n} · ${which}`,
    );
    const taken = base.filter((l) =>
      STORIES.some(
        (w) => owning.has(`${n} ${w}`) && PAGES.some((p) => shownOn(l, p + w).includes(n)),
      ),
    );
    const at = shown.map((l) => out.findIndex((x) => bare(x) === bare(l)));
    const left =
      shown.some((l) => l.kind !== "block") ||
      at.includes(-1) ||
      !taken.every((l) => asWere.has(bare(l)));
    if (typed.length === 0 || breaks.length === 0 || breaks.includes(false) || left) continue;
    const instead = typed.map((l, k): Block => {
      const was = shown[Math.min(k, shown.length - 1)];
      const place = was?.kind === "block" ? was.meta.slice(0, 2) : [];
      return { ...l, anchor: shown[k]?.anchor ?? "new", meta: [...place, ...l.meta.slice(2)] };
    });
    out = out.flatMap((l, i) => {
      const k = at.indexOf(i);
      if (k < 0) return typed.some((t) => t === l) ? [] : [l];
      return instead.slice(k, k === at.length - 1 ? undefined : k + 1);
    });
    reworded.add(own);
  }
  return {
    now: reworded.size === 0 ? now : new Map([...now, [HEADER_FOOTER_FILE, out]]),
    shown: reworded,
  };
}

/** Each block of the body's base by the section that holds it, from 1: a section's mark is its own. */
function sectionsOf(view: BaseView): Map<AnchorId, number> {
  const out = new Map<AnchorId, number>();
  let n = 1;
  for (const b of view.groups.get("body") ?? []) {
    out.set(b.anchor, n);
    if (b.block.kind === "section_mark") n++;
  }
  return out;
}

/** A set_section with no copy of the stories `made`, or null when it asks nothing else. */
function withoutCopies(op: SetSection, made: ReadonlySet<Story>): SetSection | null {
  const left = STORIES.filter((w) => asks(op.own, w) && !made.has(w));
  const { own: _own, ...rest } = op;
  const own: HeadersAndFooters | undefined =
    left.length === 2 ? true : left.length === 1 ? left[0] : undefined;
  const now = own === undefined ? rest : { ...rest, own };
  const asked = Object.keys(now).filter((k) => k !== "op" && k !== "anchor" && k !== "after");
  return asked.length > 0 ? now : null;
}

/**
 * The body's set_section changes that ask a section for its own story which this save makes from header-footer.md
 * lines (readPlacements took them as made): that story is no longer copied, and a change that asked nothing else goes.
 * One that asks a story of `shown` goes before the save's words, which are that story's and not its copy's.
 */
export function ownMade(view: BaseView, out: Collect, shown: ReadonlySet<string>): void {
  const changes = out.since(0);
  if (!changes.some((c) => (c.c === "inserted" && c.into !== undefined) || (c.c === "format" && c.ops.some((op) => op.op === "set_section")))) return;
  const section = sectionsOf(view);
  const made = new Map<number, Set<Story>>();
  for (const c of changes) {
    if (c.c !== "inserted" || c.into === undefined || c.into.story.pages !== "every") continue;
    const at = section.get(c.into.section);
    const n = at !== undefined && c.into.next === true ? at + 1 : at;
    if (n !== undefined) made.set(n, new Set([...(made.get(n) ?? []), c.into.story.which]));
  }
  const sectionOf = (op: SetSection): number =>
    (section.get(op.anchor) ?? 0) + (op.after === true ? 1 : 0);
  for (const c of changes) {
    if (c.c !== "format") continue;
    const takes = (op: DocOp): boolean =>
      op.op === "set_section" && STORIES.some((w) => shown.has(`${sectionOf(op)} ${w}`));
    const first = c.ops.some(takes) ? { first: true as const } : {};
    const ops = c.ops.flatMap((op) => {
      if (op.op !== "set_section" || op.own === undefined) return [op];
      const kinds = made.get(sectionOf(op));
      if (kinds === undefined) return [op];
      const left = withoutCopies(op, kinds);
      return left === null ? [] : [left];
    });
    if (first.first !== true && ops.length === c.ops.length && ops.every((op, k) => op === c.ops[k]))
      continue;
    out.swap(c, ops.length === 0 ? null : ({ ...c, ...first, ops } satisfies FolderChange));
  }
}
