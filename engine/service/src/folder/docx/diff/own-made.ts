// A section's own header or footer asked on its line in body.md, own footer, and that story's words written in
// header-footer.md in the same save: the lines are what the section's own shows. Own alone copies the story the section
// showed (core/ops/section-own.ts), whose paragraphs no line of this save can name, so the save makes the story new
// with the lines' words instead (made.ts), as it does for a section that shows none, and the line's own asks no copy.
import type { FolderChange, FolderLine } from "@agentic-office/contracts/folder";
import type { AnchorId, HeadersAndFooters, SetSection } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { changedSetup, readSetupWords } from "./section-words.ts";
import { endOfBase, isEndLine, isSectionLine } from "./sections.ts";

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
  now: ReadonlyMap<string, readonly FolderLine[]>,
): ReadonlySet<string> {
  const body = (view.files.get("body") ?? []).flatMap((f) => now.get(f.path) ?? []);
  const out = new Set<string>();
  if (body.some((l) => isSectionLine(l) && l.anchor === "new")) return out;
  const ask = (n: number, line: FolderLine | undefined, was: FolderLine | undefined): void => {
    if (line?.kind !== "fixed" || was?.kind !== "fixed") return;
    const before = readSetupWords(was.meta ?? []).words;
    const own = changedSetup(before, readSetupWords(line.meta ?? []).words).own;
    for (const which of STORIES) if (asks(own, which)) out.add(`${n} ${which}`);
  };
  const marks = (view.groups.get("body") ?? []).filter((b) => b.block.kind === "section_mark");
  marks.forEach((m, i) =>
    ask(i + 1, body.find((l) => l.kind !== "attach" && l.anchor === m.anchor), m.line),
  );
  ask(marks.length + 1, body.find(isEndLine), endOfBase(view)?.line);
  return out;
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
 */
export function ownMade(view: BaseView, out: Collect): void {
  const section = sectionsOf(view);
  const changes = out.since(0);
  const made = new Map<number, Set<Story>>();
  for (const c of changes) {
    if (c.c !== "inserted" || c.into === undefined || c.into.story.pages !== "every") continue;
    const at = section.get(c.into.section);
    const n = at !== undefined && c.into.next === true ? at + 1 : at;
    if (n !== undefined) made.set(n, new Set([...(made.get(n) ?? []), c.into.story.which]));
  }
  for (const c of changes) {
    if (c.c !== "format") continue;
    const ops = c.ops.flatMap((op) => {
      if (op.op !== "set_section" || op.own === undefined) return [op];
      const kinds = made.get((section.get(op.anchor) ?? 0) + (op.after === true ? 1 : 0));
      if (kinds === undefined) return [op];
      const left = withoutCopies(op, kinds);
      return left === null ? [] : [left];
    });
    if (ops.length === c.ops.length && ops.every((op, k) => op === c.ops[k])) continue;
    out.swap(c, ops.length === 0 ? null : ({ ...c, ops } satisfies FolderChange));
  }
}
