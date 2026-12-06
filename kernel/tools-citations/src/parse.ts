import { scanBlocks, type ProseBlock } from "./blocks.ts";
import { codeSpans, inside, scanMarkers, type RawMarker } from "./inline.ts";
import { blockSentences } from "./sentences.ts";
import type { Marker, ResolvedMarker, TextRange } from "./types.ts";

interface ReadBlock {
  readonly block: ProseBlock;
  readonly code: readonly TextRange[];
  readonly markers: readonly RawMarker[];
  readonly sentences: readonly TextRange[];
}

function read(text: string): readonly ReadBlock[] {
  return scanBlocks(text).map((block) => {
    const code = codeSpans(text, block);
    const markers = scanMarkers(text, block, code);
    return { block, code, markers, sentences: blockSentences(text, block, code, markers) };
  });
}

export function splitSentences(text: string): readonly TextRange[] {
  return read(text).flatMap((b) => b.sentences);
}

export function parseMarkers(text: string): readonly Marker[] {
  const out: Marker[] = [];
  for (const { code, markers, sentences } of read(text)) {
    let previous: Marker | null = null;
    for (const raw of markers) {
      const sentence = sentences.find((s) => raw.offset >= s.start && raw.offset < s.end);
      const sameSentence =
        previous !== null && sentence !== undefined && previous.offset >= sentence.start;
      let span: TextRange;
      if (sameSentence && previous !== null && text.slice(previous.end, raw.offset).trim() === "") {
        span = previous.span; // `[^S7][^S9]` binds what `[^S7,S9]` would
      } else {
        const from =
          sameSentence && previous !== null ? previous.end : (sentence?.start ?? raw.offset);
        span = trimSpan(text, from, raw.offset);
      }
      const marker: Marker =
        raw.pinQuote === null && raw.handles.length === 1
          ? { ...raw, ...prosePin(text, span, raw.offset, code), span }
          : { ...raw, span };
      out.push(marker);
      previous = marker;
    }
  }
  return out;
}

export function resolveMarkers(
  markers: readonly Marker[],
  sessionHandles: ReadonlySet<string>,
): readonly ResolvedMarker[] {
  return markers.map((marker) => ({
    marker,
    pointers: marker.handles.map((handle) => ({ handle, resolved: sessionHandles.has(handle) })),
  }));
}

function trimSpan(text: string, from: number, to: number): TextRange {
  let start = from;
  let end = to;
  while (start < end && /[\s,;:]/.test(text[start] as string)) start++;
  while (end > start && /\s/.test(text[end - 1] as string)) end--;
  return { start, end };
}

/**
 * A quotation in the answer's own prose that the marker follows is the marker's pin quote: `"4 hours"[^S7]`,
 * also with one punctuation mark between, as in `"4 hours".[^S7]`. It must sit inside the marker's span.
 */
function prosePin(
  text: string,
  span: TextRange,
  offset: number,
  code: readonly TextRange[],
): { pinQuote: string | null; pinRange: TextRange | null } {
  const none = { pinQuote: null, pinRange: null };
  let close = offset - 1;
  while (close >= span.start && (text[close] === " " || text[close] === "\t")) close--;
  if (close >= span.start && /[.,;:]/.test(text[close] as string)) close--;
  const closer = text[close];
  if (close < span.start || (closer !== '"' && closer !== "”") || inside(code, close)) return none;
  const opener = closer === '"' ? '"' : "“";
  const open = text.lastIndexOf(opener, close - 1);
  if (open < span.start || inside(code, open)) return none;
  const words = text.slice(open + 1, close);
  if (words.trim() === "" || /[\r\n]{2}/.test(words)) return none;
  return { pinQuote: words, pinRange: { start: open + 1, end: close } };
}
