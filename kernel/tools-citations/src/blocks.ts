// The block structure of a Markdown answer, as far as the citation rules need it: which text is prose, where
// each prose block starts, and which text is code. It follows CommonMark's container and leaf rules for block
// quotes, list items, fenced and indented code, ATX and setext headings, thematic breaks, and GFM tables.
// HTML blocks are read as paragraphs. A table cell is its own block, so a cell starts a sentence.
import type { TextRange } from "./types.ts";

/** One prose block: the content of each of its lines, in order, without container prefixes or edge whitespace. */
export interface ProseBlock {
  readonly segments: readonly TextRange[];
}

interface Line {
  readonly start: number;
  readonly end: number;
}

type Container = { readonly kind: "quote" } | { readonly kind: "item"; readonly indent: number };

type Leaf =
  | { readonly kind: "paragraph"; readonly segments: TextRange[] }
  | { readonly kind: "fence"; readonly char: string; readonly length: number }
  | { readonly kind: "indented" }
  | { readonly kind: "table" };

const TAB_STOP = 4;

export function scanBlocks(text: string): readonly ProseBlock[] {
  const blocks: ProseBlock[] = [];
  const stack: Container[] = [];
  let leaf: Leaf | null = null;
  const lines = splitLines(text);

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index] as Line;
    let pos = line.start;
    let matched = 0;
    for (const container of stack) {
      if (container.kind === "quote") {
        const after = quoteMarker(text, pos, line.end);
        if (after === null) break;
        pos = after;
      } else if (isBlank(text, pos, line.end)) {
        pos = line.end;
      } else {
        const indent = indentAt(text, pos, line.end);
        if (indent.columns < container.indent) break;
        pos = advanceColumns(text, pos, line.end, container.indent);
      }
      matched++;
    }

    if (matched < stack.length) {
      if (
        leaf?.kind === "paragraph" &&
        !isBlank(text, pos, line.end) &&
        !startsBlock(text, pos, line.end)
      ) {
        leaf.segments.push(trimmed(text, pos, line.end));
        continue;
      }
      leaf = null;
      stack.length = matched;
    }

    if (leaf?.kind === "fence") {
      if (closesFence(text, pos, line.end, leaf)) leaf = null;
      continue;
    }
    if (leaf?.kind === "indented") {
      if (isBlank(text, pos, line.end) || indentAt(text, pos, line.end).columns >= 4) continue;
      leaf = null;
    }
    if (isBlank(text, pos, line.end)) {
      leaf = null;
      continue;
    }

    // New containers on this line. A list item interrupts a paragraph only when CommonMark lets it.
    for (;;) {
      const quote = quoteMarker(text, pos, line.end);
      if (quote !== null) {
        leaf = null;
        stack.push({ kind: "quote" });
        pos = quote;
        continue;
      }
      if (isThematicBreak(text, pos, line.end)) break;
      const item = listMarker(text, pos, line.end);
      if (item !== null && (leaf?.kind !== "paragraph" || item.canInterrupt)) {
        leaf = null;
        stack.push({ kind: "item", indent: item.indent });
        pos = item.contentStart;
        continue;
      }
      break;
    }

    if (isBlank(text, pos, line.end)) {
      leaf = null;
      continue;
    }
    const indent = indentAt(text, pos, line.end);
    if (leaf?.kind === "paragraph" && indent.columns >= 4) {
      leaf.segments.push(trimmed(text, pos, line.end));
      continue;
    }
    if (indent.columns >= 4) {
      leaf = { kind: "indented" };
      continue;
    }
    const fence = openFence(text, pos, line.end);
    if (fence !== null) {
      leaf = fence;
      continue;
    }
    const heading = atxHeading(text, pos, line.end);
    if (heading !== null) {
      leaf = null;
      if (heading.end > heading.start) blocks.push({ segments: [heading] });
      continue;
    }
    if (leaf?.kind === "paragraph" && isSetextUnderline(text, pos, line.end)) {
      leaf = null;
      continue;
    }
    if (isThematicBreak(text, pos, line.end)) {
      leaf = null;
      continue;
    }
    if (leaf?.kind === "table") {
      if (!isDelimiterRow(text, pos, line.end)) pushCells(text, pos, line.end, blocks);
      continue;
    }
    const next = lines[index + 1];
    if (
      next !== undefined &&
      hasPipe(text, pos, line.end) &&
      isDelimiterRow(text, skipPrefixes(text, next.start, next.end), next.end)
    ) {
      leaf = { kind: "table" };
      pushCells(text, pos, line.end, blocks);
      continue;
    }
    if (leaf?.kind === "paragraph") {
      leaf.segments.push(trimmed(text, pos, line.end));
      continue;
    }
    const paragraph: Leaf = { kind: "paragraph", segments: [trimmed(text, pos, line.end)] };
    leaf = paragraph;
    blocks.push(paragraph);
  }
  return blocks;
}

function splitLines(text: string): Line[] {
  const lines: Line[] = [];
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c === 0x0a || c === 0x0d) {
      lines.push({ start, end: i });
      if (c === 0x0d && text.charCodeAt(i + 1) === 0x0a) i++;
      start = i + 1;
    }
  }
  lines.push({ start, end: text.length });
  return lines;
}

function isSpace(c: string | undefined): boolean {
  return c === " " || c === "\t";
}

function isBlank(text: string, from: number, end: number): boolean {
  for (let i = from; i < end; i++) if (!isSpace(text[i])) return false;
  return true;
}

/** The columns of leading spaces and tabs at `from`, and where they end. */
function indentAt(text: string, from: number, end: number): { columns: number; end: number } {
  let columns = 0;
  let i = from;
  for (; i < end; i++) {
    if (text[i] === " ") columns++;
    else if (text[i] === "\t") columns += TAB_STOP - (columns % TAB_STOP);
    else break;
  }
  return { columns, end: i };
}

function advanceColumns(text: string, from: number, end: number, columns: number): number {
  let seen = 0;
  let i = from;
  while (i < end && seen < columns) {
    seen += text[i] === "\t" ? TAB_STOP - (seen % TAB_STOP) : 1;
    i++;
  }
  return i;
}

function trimmed(text: string, from: number, end: number): TextRange {
  let start = from;
  let stop = end;
  while (start < stop && /\s/.test(text[start] as string)) start++;
  while (stop > start && /\s/.test(text[stop - 1] as string)) stop--;
  return { start, end: stop };
}

/** After a block quote marker and its one optional space, or null when the line has none. */
function quoteMarker(text: string, from: number, end: number): number | null {
  const indent = indentAt(text, from, end);
  if (indent.columns > 3 || text[indent.end] !== ">") return null;
  const after = indent.end + 1;
  return isSpace(text[after]) ? after + 1 : after;
}

function listMarker(
  text: string,
  from: number,
  end: number,
): { contentStart: number; indent: number; canInterrupt: boolean } | null {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return null;
  let i = lead.end;
  let ordered = false;
  let startsAtOne = false;
  if (text[i] === "-" || text[i] === "*" || text[i] === "+") {
    i++;
  } else {
    const digits = /^[0-9]{1,9}/.exec(text.slice(i, Math.min(end, i + 9)));
    if (digits === null) return null;
    const after = i + digits[0].length;
    if (text[after] !== "." && text[after] !== ")") return null;
    ordered = true;
    startsAtOne = Number(digits[0]) === 1;
    i = after + 1;
  }
  const markerWidth = lead.columns + (i - lead.end);
  if (i < end && !isSpace(text[i])) return null;
  const blank = isBlank(text, i, end);
  const gap = indentAt(text, i, end);
  // Five or more spaces after the marker start indented code inside the item, so the content sits one past it.
  const spaces = blank || gap.columns > 4 ? 1 : gap.columns;
  const contentStart = blank ? end : gap.columns > 4 ? i + 1 : gap.end;
  return {
    contentStart,
    indent: markerWidth + spaces,
    canInterrupt: !blank && (!ordered || startsAtOne),
  };
}

function isThematicBreak(text: string, from: number, end: number): boolean {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return false;
  const c = text[lead.end];
  if (c !== "*" && c !== "-" && c !== "_") return false;
  let count = 0;
  for (let i = lead.end; i < end; i++) {
    if (text[i] === c) count++;
    else if (!isSpace(text[i])) return false;
  }
  return count >= 3;
}

function openFence(text: string, from: number, end: number): Leaf | null {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return null;
  const c = text[lead.end];
  if (c !== "`" && c !== "~") return null;
  let i = lead.end;
  while (i < end && text[i] === c) i++;
  const length = i - lead.end;
  if (length < 3) return null;
  if (c === "`" && text.slice(i, end).includes("`")) return null;
  return { kind: "fence", char: c, length };
}

function closesFence(
  text: string,
  from: number,
  end: number,
  fence: { readonly char: string; readonly length: number },
): boolean {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return false;
  let i = lead.end;
  while (i < end && text[i] === fence.char) i++;
  return i - lead.end >= fence.length && isBlank(text, i, end);
}

function atxHeading(text: string, from: number, end: number): TextRange | null {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return null;
  let i = lead.end;
  while (i < end && text[i] === "#") i++;
  const level = i - lead.end;
  if (level < 1 || level > 6 || (i < end && !isSpace(text[i]))) return null;
  let stop = end;
  while (stop > i && isSpace(text[stop - 1])) stop--;
  let closing = stop;
  while (closing > i && text[closing - 1] === "#") closing--;
  if (closing < stop && (closing === i || isSpace(text[closing - 1]))) stop = closing;
  return trimmed(text, i, stop);
}

function isSetextUnderline(text: string, from: number, end: number): boolean {
  const lead = indentAt(text, from, end);
  if (lead.columns > 3) return false;
  const c = text[lead.end];
  if (c !== "=" && c !== "-") return false;
  let i = lead.end;
  while (i < end && text[i] === c) i++;
  return isBlank(text, i, end);
}

/**
 * Whether the line would start a block of its own, so it cannot be a lazy continuation of a paragraph. The
 * paragraph sits in a container this line left, so any list item with content starts a sibling, as in
 * commonmark.js, where the one-to-interrupt rule applies only inside the paragraph's own container.
 */
function startsBlock(text: string, from: number, end: number): boolean {
  if (quoteMarker(text, from, end) !== null) return true;
  if (isThematicBreak(text, from, end)) return true;
  const item = listMarker(text, from, end);
  if (item !== null && item.contentStart < end) return true;
  return openFence(text, from, end) !== null || atxHeading(text, from, end) !== null;
}

function skipPrefixes(text: string, from: number, end: number): number {
  let i = from;
  for (;;) {
    const quote = quoteMarker(text, i, end);
    if (quote === null) return i;
    i = quote;
  }
}

function hasPipe(text: string, from: number, end: number): boolean {
  for (let i = from; i < end; i++) if (text[i] === "|" && !escaped(text, i, from)) return true;
  return false;
}

const DELIMITER_CELL = /^\s*:?-+:?\s*$/;

function isDelimiterRow(text: string, from: number, end: number): boolean {
  const row = text.slice(from, end).trim();
  if (!/^[|:\-\s]+$/.test(row) || !row.includes("-")) return false;
  const inner = row.replace(/^\|/, "").replace(/\|$/, "");
  if (!row.includes("|") && !DELIMITER_CELL.test(inner)) return false;
  return inner.split("|").every((cell) => DELIMITER_CELL.test(cell));
}

function pushCells(text: string, from: number, end: number, blocks: ProseBlock[]): void {
  const line = trimmed(text, from, end);
  let cellStart = line.start;
  let stop = line.end;
  if (text[cellStart] === "|") cellStart++;
  if (stop > cellStart && text[stop - 1] === "|" && !escaped(text, stop - 1, line.start)) stop--;
  for (let i = cellStart; i <= stop; i++) {
    if (i === stop || (text[i] === "|" && !escaped(text, i, line.start))) {
      const cell = trimmed(text, cellStart, i);
      if (cell.end > cell.start) blocks.push({ segments: [cell] });
      cellStart = i + 1;
    }
  }
}

/** Whether the character at `at` is escaped by an odd run of backslashes that starts at or after `floor`. */
export function escaped(text: string, at: number, floor: number): boolean {
  let slashes = 0;
  for (let i = at - 1; i >= floor && text[i] === "\\"; i--) slashes++;
  return slashes % 2 === 1;
}
