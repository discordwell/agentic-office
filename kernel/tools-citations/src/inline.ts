// Inline structure inside one prose block: code spans, and the markers outside them.
import { escaped, type ProseBlock } from "./blocks.ts";
import { HANDLE_SOURCE } from "./handle.ts";
import type { Handle, TextRange } from "./types.ts";

/** A marker as the grammar reads it, before its span and any prose pin quote are known. */
export interface RawMarker {
  readonly offset: number;
  readonly end: number;
  readonly handles: readonly Handle[];
  readonly pinQuote: string | null;
  readonly pinRange: TextRange | null;
}

/**
 * Code spans in CommonMark's sense: a run of n backticks opens one, the next run of exactly n closes it, and an
 * unclosed run is literal. A backslash escapes the first backtick of a run. Spans may cross the block's lines.
 */
export function codeSpans(text: string, block: ProseBlock): readonly TextRange[] {
  const runs: { start: number; length: number; segment: number }[] = [];
  block.segments.forEach((segment, index) => {
    for (let i = segment.start; i < segment.end; i++) {
      if (text[i] !== "`") continue;
      let stop = i;
      while (stop < segment.end && text[stop] === "`") stop++;
      let start = i;
      if (escaped(text, i, segment.start)) start++;
      if (stop > start) runs.push({ start, length: stop - start, segment: index });
      i = stop - 1;
    }
  });
  const spans: TextRange[] = [];
  let next = 0;
  while (next < runs.length) {
    const open = runs[next] as (typeof runs)[number];
    let close = -1;
    for (let j = next + 1; j < runs.length; j++) {
      if ((runs[j] as (typeof runs)[number]).length === open.length) {
        close = j;
        break;
      }
    }
    if (close === -1) {
      next++;
      continue;
    }
    const closing = runs[close] as (typeof runs)[number];
    spans.push({ start: open.start, end: closing.start + closing.length });
    next = close + 1;
  }
  return spans;
}

// `[^` then handles joined by commas, then an optional quoted pin, then `]`, all on one line.
const MARKER = new RegExp(
  `\\[\\^(${HANDLE_SOURCE}(?:[ \\t]*,[ \\t]*${HANDLE_SOURCE})*)` +
    `(?:[ \\t]+(?:"([^"\\n\\r]*)"|“([^”\\n\\r]*)”))?[ \\t]*\\]`,
  "y",
);

export function scanMarkers(
  text: string,
  block: ProseBlock,
  code: readonly TextRange[],
): readonly RawMarker[] {
  const markers: RawMarker[] = [];
  for (const segment of block.segments) {
    for (let i = segment.start; i < segment.end - 1; i++) {
      if (text[i] !== "[" || text[i + 1] !== "^") continue;
      if (inside(code, i) || escaped(text, i, segment.start)) continue;
      MARKER.lastIndex = i;
      const match = MARKER.exec(text);
      if (match === null || MARKER.lastIndex > segment.end) continue;
      const handles = [
        ...new Set((match[1] as string).split(",").map((h) => h.trim())),
      ] as Handle[];
      const quote = match[2] ?? match[3];
      let pinQuote: string | null = null;
      let pinRange: TextRange | null = null;
      if (quote !== undefined) {
        // A pin quote takes one handle, and asserts words, so an empty one is no marker.
        if (handles.length !== 1 || quote.trim() === "") continue;
        const quoteStart = i + match[0].search(/["\u201c]/) + 1;
        pinQuote = quote;
        pinRange = { start: quoteStart, end: quoteStart + quote.length };
      }
      markers.push({ offset: i, end: MARKER.lastIndex, handles, pinQuote, pinRange });
      i = MARKER.lastIndex - 1;
    }
  }
  return markers;
}

export function inside(ranges: readonly TextRange[], at: number): boolean {
  for (const range of ranges) if (at >= range.start && at < range.end) return true;
  return false;
}
