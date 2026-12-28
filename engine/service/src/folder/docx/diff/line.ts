// A line in the folder's notation from its parts, for a problem's `wrote` and `instead`: the line as the agent wrote
// it, or with the refused part as the base had it. The renderer's own pieces print it, so the line reads back as the
// parts it was built from.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm, FolderLine } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { MERGED_ABOVE } from "../parse/cell.ts";
import { END_LINE, SECTION_LINE } from "../parse/line.ts";
import { escapedBlock, escapedRow, INDENT, partLead } from "../render/lines.ts";
import {
  faceWords,
  renderMarked,
  type FaceOf,
} from "@agentic-office/contracts/marks";

/** A parsed line's spans as written: each text's face is its span's words. */
const writtenFace: FaceOf = (look) => (look === undefined ? "" : faceWords(look).join(" · "));

export type BlockLine = Extract<FolderLine, { kind: "block" }>;
export type RowLine = Extract<FolderLine, { kind: "row" }>;
export interface BlockParts {
  readonly meta: readonly string[];
  readonly marker: BlockLine["marker"];
  readonly label: string | null;
  readonly text: readonly InlineToken[];
}

const MERGED = "⟨merged⟩";

function markerText(marker: BlockLine["marker"]): string | null {
  if (marker === null) return null;
  return marker.m === "heading" ? "#".repeat(marker.level) : `${"  ".repeat(marker.level - 1)}-`;
}

const withAnchor = (anchor: AnchorId | null, content: string): string =>
  anchor === null ? content : content === "" ? `{${anchor}}` : `{${anchor}} ${content}`;

/** `face`: texts whose faces were made shown (diff/faces.ts) print in spans again. */
export function blockContent(p: BlockParts, face?: FaceOf): string {
  const pieces = [
    p.meta.length === 0 ? null : `[${p.meta.join(" · ")}]`,
    markerText(p.marker),
    p.label === null ? null : `⟨${p.label}⟩`,
    renderMarked(p.text, [], face),
  ].filter((x): x is string => x !== null && x !== "");
  return escapedBlock(pieces.join(" "));
}

export const blockText = (anchor: AnchorId | null, p: BlockParts, face?: FaceOf): string =>
  withAnchor(anchor, blockContent(p, face));

/**
 * A cell paragraph's {anchor}, its own indent, tab and alignment words, and its form (its tag, marker and label), which
 * ao's row lines print before its words.
 */
export interface PartHead {
  readonly id: AnchorId | null;
  readonly look: readonly string[];
  readonly form?: CellForm | null;
}

/** A row's places' fills and merges, as a row line gives them (FolderLine row's `fills` and `above`). */
export interface PlaceLooks {
  readonly fills?: readonly (string | null)[];
  readonly above?: readonly boolean[];
}

/**
 * One grid place: its paragraphs joined by " ¶ ", each after its head, its cell's fill first; ⟨merged above⟩, or
 * ⟨merged⟩ for a place with none.
 */
function placeText(
  paras: readonly (readonly InlineToken[])[],
  face: FaceOf,
  heads: readonly PartHead[],
  fill: string | null,
  above: boolean,
): string {
  if (above) return MERGED_ABOVE;
  if (paras.length === 0) return MERGED;
  return paras
    .map((p, i) => {
      const h = heads[i];
      const id = h === undefined || h.id === null || i === 0 ? [] : [`{${h.id}}`];
      const lead = partLead(h?.form, h?.look ?? [], i === 0 ? fill : null);
      return [...id, ...lead, renderMarked(p, [], face)].filter((x) => x !== "").join(" ");
    })
    .join(" ¶ ");
}

/** `face`: how its texts' faces print; by default as a parsed line's spans were written. `heads`: by place. */
export function rowText(
  anchor: AnchorId | null,
  cells: readonly (readonly (readonly InlineToken[])[])[],
  face: FaceOf = writtenFace,
  heads: readonly (readonly PartHead[])[] = [],
  looks: PlaceLooks = {},
): string {
  const places = cells.map((c, k) =>
    placeText(c, face, heads[k] ?? [], looks.fills?.[k] ?? null, looks.above?.[k] === true),
  );
  return withAnchor(anchor, escapedRow(`| ${places.join(" | ")} |`));
}

/** A line of a table in a cell, its content indented after its anchor (render/body.ts). */
function indented(line: FolderLine, text: string): string {
  if (line.kind === "block" || line.kind === "attach" || line.nested !== true) return text;
  const anchor = /^\{[0-9a-z]{6}\} /u.exec(text)?.[0] ?? "";
  return `${anchor}${INDENT}${text.slice(anchor.length)}`;
}

/**
 * Whether a line is another as it was read, part for part, wherever each stands: a line nobody typed in reads as the
 * very objects its base line does (parse/line.ts readKept), so what a step makes of it is known without a second look.
 */
export function untyped(a: FolderLine, b: FolderLine | undefined): boolean {
  if (a === b) return true;
  if (b === undefined || a.kind !== b.kind) return false;
  const [x, y] = [a, b] as Readonly<Record<string, unknown>>[];
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length && keys.every((k) => k === "at" || x?.[k] === y?.[k]);
}

/** Lines each as `made` makes it: the very list where none is another line then. */
export function mapped(lines: readonly FolderLine[], made: (l: FolderLine, k: number) => FolderLine): readonly FolderLine[] {
  return sameList(lines, lines.map(made));
}

/** `now`, or the very list `lines` where it holds the same ones. */
export const sameList = (lines: readonly FolderLine[], now: readonly FolderLine[]): readonly FolderLine[] =>
  now.length === lines.length && now.every((l, k) => l === lines[k]) ? lines : now;

/** Whether two lines say the same, wherever each stands. */
export const sameLine = (a: FolderLine, b: FolderLine): boolean =>
  untyped(a, b) || JSON.stringify({ ...a, at: null }) === JSON.stringify({ ...b, at: null });

/** Any parsed line as the folder would write it. */
export function lineText(line: FolderLine): string {
  return indented(line, unindented(line));
}

function unindented(line: FolderLine): string {
  if (line.kind === "block")
    return blockText(line.anchor === "new" ? null : line.anchor, line, writtenFace);
  if (line.kind === "row")
    return rowText(
      line.anchor === "new" ? null : line.anchor,
      line.cells,
      writtenFace,
      line.cells.map((c, k) =>
        c.map((_, i) => ({
          id: line.ids?.[k]?.[i] ?? null,
          look: line.looks?.[k]?.[i] ?? [],
          form: line.forms?.[k]?.[i] ?? null,
        })),
      ),
      line,
    );
  if (line.kind === "fixed") {
    // A section's line keeps its page setup's [ ]; a table's line is said without its look.
    const setup =
      line.meta !== undefined && (SECTION_LINE.test(line.raw) || line.raw === END_LINE)
        ? `[${line.meta.join(" · ")}] `
        : "";
    return `${line.anchor === "new" ? "" : `{${line.anchor}} `}${setup}${line.raw}`;
  }
  return `  ↳ ${line.raw}`;
}
