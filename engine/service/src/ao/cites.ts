// Citation markers in a Word folder's save. Where a host writes citations, a save reads each marker the agent wrote
// in a changed body line, by the one grammar (@agentic-office/tools-citations): [^S1], [^S1,S2], [^S1 "exact words"].
// It takes the marker out of the line before the folder's own save reads it, and keeps what the marker cites: its
// handles, its pin quote, and the words before it in its sentence, in match text. After the save those words get the
// carriers (cited.ts). Pure: no Node, no session.
import type { LineAt } from "@agentic-office/contracts/folder";
import { breaksOf, parseInline, tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { parseMarkers, type Marker } from "@agentic-office/tools-citations";
import { anchorsIn, readContent } from "../folder/docx/parse/index.ts";
import { lineForm } from "../folder/docx/parse/line.ts";

/** One citation a save asks for: where its line is, what it cites, and the words it cites. */
export interface CiteMarker {
  readonly at: LineAt;
  /** The block the line shows; null for a line the save adds. */
  readonly anchor: AnchorId | null;
  /** The line's words without its markers, in match text: its block's text once saved; null for a `more` line. */
  readonly clean: string | null;
  /** The marker as written, "[^S1]", which the receipt names. */
  readonly written: string;
  readonly handles: readonly string[];
  readonly pinQuote: string | null;
  /** The words it cites, in match text; "" when none come before it in its sentence. */
  readonly words: string;
  /** Which occurrence of the words in the clean line it cites, from 1. */
  readonly occurrence: number;
}

/** A line whose markers stay its text: in a table row or a fixed line, or with none the grammar reads. */
export interface KeptMarkers {
  readonly at: LineAt;
  readonly why: "not_a_paragraph" | "unread";
}

export interface CitesRead {
  readonly markers: readonly CiteMarker[];
  /** Each body file a marker was taken out of, by path, as the folder's save reads it. */
  readonly texts: ReadonlyMap<string, string>;
  readonly kept: readonly KeptMarkers[];
  /** The anchors the base's body lines show: a block with another is one the save added. */
  readonly issued: ReadonlySet<AnchorId>;
}

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");
/** What a line must hold to be read for markers: a handle's first two signs after "[^". */
const MARKERISH = /\[\^S[1-9]/u;

/** A text with ranges taken out, and where an offset of the text lands in the result. */
function cut(
  text: string,
  ranges: readonly (readonly [number, number])[],
): { out: string; at: (offset: number) => number } {
  let out = "";
  let from = 0;
  for (const [s, e] of ranges) {
    out += text.slice(from, s);
    from = e;
  }
  out += text.slice(from);
  const at = (offset: number): number =>
    offset - ranges.reduce((n, [s, e]) => n + (e <= offset ? e - s : 0), 0);
  return { out, at };
}

/** A marker's range with the spaces before it, which go with it, but none before `floor`. */
function withSpaces(text: string, start: number, end: number, floor: number): [number, number] {
  let s = start;
  while (s > floor && (text[s - 1] === " " || text[s - 1] === "\t")) s--;
  return [s, end];
}

/** Markers that follow one another with nothing between cite the same words: one citation names them all. */
function joined(found: readonly Marker[]): Marker[][] {
  const out: Marker[][] = [];
  for (const m of found) {
    const last = out.at(-1)?.at(-1);
    if (last !== undefined && last.span.start === m.span.start && last.span.end === m.span.end)
      out.at(-1)?.push(m);
    else out.push([m]);
  }
  return out;
}

function occurrenceOf(clean: string, words: string, at: number): number {
  let n = 1;
  for (let i = clean.indexOf(words); i !== -1 && i < at; i = clean.indexOf(words, i + 1)) n++;
  return n;
}

interface LineRead {
  readonly line: string;
  readonly markers: readonly CiteMarker[];
}

/**
 * The tokens of a line's words, the block it shows, and where its words start in the raw line; or why its markers
 * stay text: a row or a fixed line, or a line the grammar does not read, which the save names itself.
 */
function wordsOf(raw: string, issued: ReadonlySet<AnchorId>) {
  const { form } = lineForm(raw, issued);
  if (form === null) return "unread";
  if (form.k === "more")
    return {
      tokens: parseInline(breaksOf(form.rest)).tokens,
      anchor: form.anchor,
      whole: false,
      floor: raw.length - form.rest.length,
    };
  if (form.k !== "line") return "unread";
  const read = readContent(form.content, form.anchor !== "new").content;
  if (read === null) return "unread";
  if (read.k !== "block") return "not_a_paragraph";
  const anchor = form.anchor === "new" ? null : form.anchor;
  return { tokens: read.text, anchor, whole: true, floor: raw.length - form.content.length };
}

/** A changed line's markers, and the line without them; null when they stay its text. */
function lineMarkers(
  raw: string,
  issued: ReadonlySet<AnchorId>,
  at: LineAt,
): LineRead | KeptMarkers["why"] {
  const words = wordsOf(raw, issued);
  if (typeof words === "string") return words;
  const mt = tokensMatchText(words.tokens);
  const found = parseMarkers(mt);
  if (found.length === 0) return "unread";
  // Each marker as the raw line writes it, in order: a marker is words to the line's grammar, so it is there as typed.
  const rawRanges: [number, number][] = [];
  let from = words.floor;
  for (const m of found) {
    const literal = mt.slice(m.offset, m.end);
    const i = raw.indexOf(literal, from);
    // \[ writes a bracket as the document's own text: that marker is words, and so is the rest of the line's.
    if (i < 0 || raw[i - 1] === "\\") return "unread";
    rawRanges.push(withSpaces(raw, i, i + literal.length, words.floor));
    from = i + literal.length;
  }
  const clean = cut(
    mt,
    found.map((m) => withSpaces(mt, m.offset, m.end, 0)),
  );
  const markers = joined(found).map((group): CiteMarker => {
    const first = group[0] as Marker;
    const text = mt.slice(first.span.start, first.span.end);
    const handles = [...new Set(group.flatMap((m) => m.handles))];
    return {
      at,
      anchor: words.anchor,
      clean: words.whole ? clean.out : null,
      written: group.map((m) => mt.slice(m.offset, m.end)).join(""),
      handles,
      pinQuote: group.length === 1 ? first.pinQuote : null,
      words: text,
      occurrence: occurrenceOf(clean.out, text, clean.at(first.span.start)),
    };
  });
  return { line: cut(raw, rawRanges).out, markers };
}

/**
 * The markers of every body line the agent changed since the folder's base, and those files without them. A line the
 * base already holds is the document's own text, read as it is.
 */
export function citesIn(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): CitesRead {
  const markers: CiteMarker[] = [];
  const texts = new Map<string, string>();
  const kept: KeptMarkers[] = [];
  const everyIssued = new Set(
    [...base].flatMap(([path, text]) => (isBody(path) ? [...anchorsIn(text)] : [])),
  );
  for (const [path, text] of now) {
    if (!isBody(path)) continue;
    const was = base.get(path) ?? "";
    const lines = new Set(was.split("\n"));
    const issued = anchorsIn(was);
    let changed = false;
    const out = text.split("\n").map((raw, i) => {
      if (lines.has(raw) || !MARKERISH.test(raw)) return raw;
      const at = { file: path, line: i + 1 };
      const read = lineMarkers(raw, issued, at);
      if (typeof read === "string") {
        kept.push({ at, why: read });
        return raw;
      }
      markers.push(...read.markers);
      changed = true;
      return read.line;
    });
    if (changed) texts.set(path, out.join("\n"));
  }
  return { markers, texts, kept, issued: everyIssued };
}
