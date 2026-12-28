// notes.md and header-footer.md. notes.md: one line per note paragraph after its anchor, a note's first paragraph
// as "[^1]:" in place of its own number. header-footer.md: under protection a description, one "section 1 ·
// header: …" line per paragraph; opened by a policy, block lines with the placement as their tag.
import type { ProjectedBlock, TextBlock } from "@agentic-office/contracts";
import type { LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import { readNote } from "../parse/file.ts";
import {
  atomText,
  breaksOf,
  minimalEscapes,
  parseInline,
  renderMarked,
} from "@agentic-office/contracts/marks";
import { fixedAttach, rowAttach, rowKeys, textAttach } from "./attach.ts";
import { enclosed } from "./body.ts";
import {
  anchoredLines,
  blockContent,
  factsOf,
  fixedContent,
  INDENT,
  rowContent,
  type LineContext,
} from "./lines.ts";

export interface Rendered {
  readonly text: string;
  readonly at: ReadonlyMap<AnchorId, LineAt>;
}

const isNoteRef = (t: TextBlock["inline"][number] | undefined, scope: StoryScope): boolean =>
  t?.t === "atom" && t.atom === "note_ref" && t.token.startsWith(`⟦${scope} `);

/**
 * notes.md: the footnotes, then the endnotes, each kind in the order of its numbers, which is the body's: a note a save
 * adds is last in its part (core/constructs/write-notes.ts) wherever its reference stands.
 */
export function renderNotes(blocks: readonly ProjectedBlock[], ctx: LineContext): Rendered {
  const lines: string[] = [];
  const at = new Map<AnchorId, LineAt>();
  const listed = new Set<never>();
  for (const scope of ["fn", "en"] as const) {
    const notes: { mark: string; blocks: TextBlock[] }[] = [];
    for (const b of blocks) {
      if (b.scope !== scope || !("text" in b)) continue;
      const first = b.inline[0];
      const token = isNoteRef(first, scope) && first?.t === "atom" ? first.token : b.opens;
      if (token !== undefined) notes.push({ mark: atomText(token).slice(2, -1), blocks: [] });
      if (notes.length === 0) notes.push({ mark: "0", blocks: [] });
      notes.at(-1)?.blocks.push(b);
    }
    const number = (mark: string): number => Number.parseInt(mark.replace(/^e/u, ""), 10) || 0;
    for (const { mark, blocks: own } of notes.sort((a, b) => number(a.mark) - number(b.mark)))
      for (const [k, b] of own.entries()) {
        const meta = factsOf(b, ctx.styleMarks.get(b.anchor) ?? []);
        const words = k === 0 && mark !== "0" && b.opens === undefined ? b.inline.slice(1) : b.inline;
        const text = renderMarked(words, ctx.styleMarks.get(b.anchor) ?? []);
        const head = `${meta.length === 0 ? "" : `[${meta.join(" · ")}] `}[^${mark}]${k === 0 && mark !== "0" ? ":" : " "}`;
        const content = minimalEscapes(`${head}${text}`, (c) => JSON.stringify(readNote(c)));
        at.set(b.anchor, { file: "notes.md", line: lines.length + 1 });
        lines.push(...anchoredLines(b.anchor, content), ...textAttach(b, listed));
      }
  }
  return { text: lines.map((l) => `${l}\n`).join(""), at };
}

/** How many notes of each kind the document has: their first paragraphs, which start with the note's own number. */
export function noteCounts(blocks: readonly ProjectedBlock[]): {
  readonly footnotes: number;
  readonly endnotes: number;
} {
  const first = (scope: StoryScope): number =>
    blocks.filter((b) => b.scope === scope && "text" in b && (isNoteRef(b.inline[0], scope) || b.opens !== undefined)).length;
  return { footnotes: first("fn"), endnotes: first("en") };
}

const HEADER_FOOTER = /^(hdr|ftr)\d+$/u;
export const isHeaderFooter = (scope: StoryScope): boolean => HEADER_FOOTER.test(scope);

function placeOf(scope: StoryScope, placement: ReadonlyMap<StoryScope, string>): string {
  return (
    placement.get(scope) ?? `${scope.startsWith("hdr") ? "header" : "footer"} ${scope.slice(3)}`
  );
}

/** One line's content for a header or footer block under protection: its words, a row or a fixed line. */
function protectedContent(b: ProjectedBlock, ctx: LineContext): string | null {
  if ("text" in b) {
    if (b.inCell !== null) return null;
    const text = renderMarked(b.inline, ctx.styleMarks.get(b.anchor) ?? []);
    return minimalEscapes(text, (c) => JSON.stringify(parseInline(breaksOf(c))));
  }
  if (b.kind === "row") return rowContent(b, ctx).content;
  if (b.kind === "table" || b.kind === "opaque" || b.kind === "section_mark")
    return fixedContent(b);
  return null;
}

/** The blocks of the headers and footers some section draws: those `placement` names (placement.ts). */
export const drawnParts = (
  blocks: readonly ProjectedBlock[],
  placement: ReadonlyMap<StoryScope, string>,
): ProjectedBlock[] => blocks.filter((b) => isHeaderFooter(b.scope) && placement.has(b.scope));

/**
 * header-footer.md, read only when no header or footer text may be edited, nor a text box's words: the document
 * restricts editing, or a policy protects them; not where `everyLine` is named (FolderSwitches). A letterhead's line in an editable file is refused by the save, as in the body.
 */
export function renderHeaderFooter(
  blocks: readonly ProjectedBlock[],
  placement: ReadonlyMap<StoryScope, string>,
  ctx: LineContext,
  everyLine: boolean,
): Rendered & { readonly editable: boolean } {
  const parts = drawnParts(blocks, placement);
  const open = (b: ProjectedBlock): boolean =>
    "text" in b ? b.editable.edit : b.kind === "opaque" && b.plain !== undefined;
  const editable = everyLine || parts.some(open);
  const lines = editable ? [] : ["Headers and footers · read only: protected in this document"];
  const at = new Map<AnchorId, LineAt>();
  const listed = rowKeys(parts);
  // What a cell holds is on its row's line, and a table there follows that line, indented, as in the body: a line of its
  // own between two rows would part the table, and with it the cells joined down over them.
  const nested = ctx.nested ?? new Set<AnchorId>();
  const inRow = enclosed(parts, nested);
  for (const b of parts) {
    if (inRow.has(b.anchor)) continue;
    const where = placeOf(b.scope, placement);
    if (editable && "text" in b && b.inCell === null) {
      at.set(b.anchor, { file: "header-footer.md", line: lines.length + 1 });
      lines.push(
        ...anchoredLines(b.anchor, blockContent(b, ctx, [where])),
        ...textAttach(b, listed),
      );
      continue;
    }
    const content = protectedContent(b, ctx);
    if (content === null) continue;
    at.set(b.anchor, { file: "header-footer.md", line: lines.length + 1 });
    const indent = nested.has(b.anchor) ? INDENT : "";
    lines.push(editable ? `{${b.anchor}} ${indent}${content}` : `${where}: ${content}`);
    if ("text" in b) lines.push(...textAttach(b, listed));
    else if (b.kind === "row") lines.push(...rowAttach(b, ctx.byAnchor, listed));
    else if (b.kind !== "cell") lines.push(...fixedAttach(b));
  }
  // What a row's cells hold is on its line, so a change in it finds the paragraph it is of, as in the body.
  for (const [a, row] of inRow) {
    const line = at.get(row);
    if (line !== undefined && !at.has(a)) at.set(a, line);
  }
  return { text: lines.map((l) => `${l}\n`).join(""), at, editable };
}
