// One line of a slide file read back: a piece line's anchor, label, box, facts and words, a table row's cells, a ` ·
// `-list of chart values, the `\n` a line writes for a line break, and a * that pairs with nothing, a literal star.
import { readInline } from "@agentic-office/contracts/marks";
import type { ChartStack } from "@agentic-office/types";
import { arrowLead, isArrowLine } from "./arrow-line.ts";
import type { CellNode, InchBox, NewKind, SlideSize } from "./tree.ts";

/**
 * A line's words in the notation a save sends: `\n` a line break (↵), `\\n` a backslash and an n, a raw tab ⇥, a raw
 * no-break space ⍽, so the two spellings of each are one character in every comparison.
 */
export const lineTail = (s: string): string =>
  s
    .replace(/\\\\n|\\n/gu, (m) => (m === "\\n" ? "↵" : "\\n"))
    .replace(/\t/gu, "⇥")
    .replace(/ /gu, "⍽");

/**
 * A line's words read as Word's folder reads them, a run of * or ~~ that pairs with nothing a literal one, in the
 * strict notation the typed tools take: each such character escaped, one at a time while the words read the same.
 */
function notationOf(s: string): string {
  const read = (t: string): string => JSON.stringify(readInline(t).tokens);
  const same = read(s);
  let out = s;
  for (let u = readInline(out).stray; u !== null; u = readInline(out).stray) {
    const now = out;
    const next = [u.at, u.at + u.what.length - 1]
      .map((i) => `${now.slice(0, i)}\\${now.slice(i)}`)
      .find((t) => read(t) === same);
    if (next === undefined) return s;
    out = next;
  }
  return out;
}

/** A line's words as lineTail gives them, in the strict notation (notationOf). */
export const wordsIn = (s: string): string => notationOf(lineTail(s));

/** ⍽ as the no-break space it stands for, in words the engine takes as written. */
export const nbsp = (s: string): string => s.replaceAll("⍽", " ");

/** A line's words for a field the engine takes as plain text (alt text, the file's properties): ↵ ⇥ ⍽ as they are. */
export const plainOf = (s: string): string => nbsp(s.replaceAll("↵", "\n").replaceAll("⇥", "\t"));

/** A ` · `-list, with its last part `and N more …` taken off as `cut`. */
export function splitList(value: string): { readonly list: string[]; readonly cut: boolean } {
  const parts = value === "" ? [] : value.split(" · ");
  const cut = parts.length > 0 && /^and \d+ more /u.test(parts.at(-1) ?? "");
  return { list: (cut ? parts.slice(0, -1) : parts).map((x) => lineTail(x.trim())), cut };
}

/** A chart's point with no value, as its series line shows it; a save also reads nothing between two `·` so. */
export const EMPTY_POINT = "(empty)";

/** The key of a chart's line of text sizes, `text size: title 18 pt · legend 10 pt`. */
export const SIZES_KEY = "text size";

/** The key of a chart's number format line, `number format: #,##0`. */
export const FORMAT_KEY = "number format";

/** The key of a chart's line of where its value axis starts and ends, `value axis: 0 to auto`. */
export const AXIS_KEY = "value axis";

/** A chart's line of how its series stack, by stacking: `stacked`, `100% stacked`. */
export const STACK_LINES: Readonly<Record<ChartStack, string>> = {
  stacked: "stacked",
  percent: "100% stacked",
};

/** A `value axis:` line's value: each end a number, or auto where the application sets it. */
export const axisText = (min: number | null, max: number | null): string =>
  `${min ?? "auto"} to ${max ?? "auto"}`;

/** A `value axis:` line's two ends, null for auto; a string says why the line is none. */
export function axisRangeOf(
  text: string,
): { readonly min: number | null; readonly max: number | null } | string {
  const ends = /^(\S+) to (\S+)$/u.exec(text.trim());
  const end = (s: string): number | null | undefined => {
    if (s === "auto") return null;
    const n = Number(s.replaceAll(",", ""));
    return s.trim() !== "" && Number.isFinite(n) ? n : undefined;
  };
  const [min, max] = [end(ends?.[1] ?? ""), end(ends?.[2] ?? "")];
  if (min === undefined || max === undefined)
    return "a value axis is its start and end, each a number or auto, as `0 to auto`";
  if (min !== null && max !== null && min >= max)
    return `a value axis starts below its end: ${min} is not below ${max}`;
  return { min, max };
}

/** A `number format:` line's codes: the values' own, then each part drawn in another, as `value axis 0%`. */
export function formatsOf(text: string): {
  readonly own: string;
  readonly parts: readonly string[];
} {
  const [own = "", ...parts] = text.split(" · ").map((x) => x.trim());
  return { own, parts };
}

/** A series line's values: split at each `·` whatever the spaces, a value left out read as EMPTY_POINT. */
export function splitValues(value: string): { readonly list: string[]; readonly cut: boolean } {
  const parts = value.trim() === "" ? [] : value.split("·").map((x) => x.trim());
  const cut = parts.length > 0 && /^and \d+ more /u.test(parts.at(-1) ?? "");
  const list = (cut ? parts.slice(0, -1) : parts).map((x) =>
    x === "" ? EMPTY_POINT : lineTail(x),
  );
  return { list, cut };
}

/** A row's cells: split at each `|` not written `\|`, one space taken off each side, an anchor first where there is one. */
export function unescapeCells(s: string): CellNode[] {
  const segments: string[] = [];
  let cur = "";
  for (let i = 0; i < s.length; i++) {
    const c = s.charAt(i);
    if (c === "\\" && s.charAt(i + 1) === "|") {
      cur += "|";
      i++;
    } else if (c === "|") {
      segments.push(cur);
      cur = "";
    } else cur += c;
  }
  segments.push(cur);
  const inner = segments.slice(1, s.trimEnd().endsWith("|") ? -1 : undefined);
  return inner.map((seg) => {
    const t = seg.replace(/^ /u, "").replace(/ $/u, "");
    const m = /^\{([a-z0-9]+)\}(?: (.*))?$/u.exec(t);
    return m === null
      ? { anchor: null, text: wordsIn(t.trim()) }
      : { anchor: m[1] ?? null, text: wordsIn(m[2] ?? "") };
  });
}

const NUM = "-?\\d+(?:\\.\\d+)?";
/** The words that centre a piece on the slide where its x or y stands, any of them on either axis. */
export const CENTRE = "center|centre|middle";
const BOX = new RegExp(
  `(?:^| · )x (${NUM}|${CENTRE}) y (${NUM}|${CENTRE}) w (${NUM}) h (${NUM})`,
  "u",
);
const CENTRED = new RegExp(`^(?:${CENTRE})$`, "u");
/** A part of a piece's line meant as its box: sides named one after another, each with a word or a figure. */
const SIDE = "[xywh] \\S+(?: (?:in|cm|mm|pt))?";
const TRIED = new RegExp(`^(?:${SIDE}(?: ${SIDE})+|[xywh] (?:-?[\\d.,]+\\S*|${CENTRE})(?: in)?)$`, "u");

/** Whether a line gives a box, as a piece's line does. */
export const holdsBox = (s: string): boolean => BOX.test(s);

/** Where a side of `length` starts so that it sits in the middle of `whole`, to the hundredth a line writes. */
const middle = (whole: number | undefined, length: number): number =>
  whole === undefined ? 0 : Math.round(((whole - length) / 2) * 100 + 1e-6) / 100;

/**
 * The box a line writes, in inches, and where it sits in the line; `x center` and `y middle` give the figure that
 * centres it on a slide of `size`, 0 where the size is not known.
 */
function boxIn(
  rest: string,
  size?: SlideSize,
): { readonly box: InchBox; readonly from: number; readonly to: number } | null {
  const m = BOX.exec(rest);
  if (m === null) return null;
  const [w, h] = [Number(m[3]), Number(m[4])];
  const [cx, cy] = [CENTRED.test(m[1] ?? ""), CENTRED.test(m[2] ?? "")];
  const [x, y] = [cx ? middle(size?.w, w) : Number(m[1]), cy ? middle(size?.h, h) : Number(m[2])];
  const centred = cx || cy ? { centred: { x: cx, y: cy } } : {};
  return { box: { x, y, w, h, ...centred }, from: m.index, to: m.index + m[0].length };
}

/** Where a piece line's own facts end and its words start, the index of the `: ` after its box; -1 with none. */
export const wordsAt = (s: string): number => s.indexOf(": ", boxIn(s)?.to ?? 0);

/** What a top-level line with no anchor starts. */
export function newKind(label: string): NewKind | null {
  if (/^text box\b/u.test(label)) return "text box";
  if (/^table\b/u.test(label)) return "table";
  if (/^chart\b/u.test(label)) return "chart";
  if (/^pieces\b/u.test(label)) return "pieces";
  if (/^picture\b/u.test(label)) return "picture";
  if (/^drawing\b/u.test(label)) return "drawing";
  if (isArrowLine(label)) return "arrow";
  return /^[A-Za-z][\w ]*$/u.test(label) ? "placeholder" : null;
}

export interface PieceHead {
  readonly anchor: string | null;
  readonly label: string;
  readonly kind: NewKind | null;
  readonly box: InchBox | null;
  /** The part meant as the box that gives no four figures, `x left y 5.00 w 3.00 h 0.60`; null with none. */
  readonly badBox: string | null;
  readonly facts: readonly string[];
  readonly text: string | null;
}

/** Why a part meant as a box is none, with the form. */
export const noBoxWhy = (badBox: string): string =>
  `"${badBox}" is no box: a line gives its x, y, w and h in that order, as figures in inches from the slide's top left, \`x 1.00 y 2.00 w 3.00 h 1.00\`; \`x center\` and \`y middle\` centre the piece on the slide`;

/** A line's leading `{anchor}`, and the rest of the line. */
function anchorOf(s: string): { readonly anchor: string | null; readonly rest: string } {
  const m = /^\{([a-z0-9]+)\} ?(.*)$/u.exec(s);
  return m === null ? { anchor: null, rest: s } : { anchor: m[1] ?? null, rest: m[2] ?? "" };
}

/**
 * A new line with a box whose placeholder's name stands before a new piece's form, `content: table · x … y …`: the
 * new piece the form names, in its box, as a placeholder's line with no box names its fill.
 */
const PLACED_FORM = /^[A-Za-z][\w ]*: ((?:table|chart|pieces|picture|drawing)\b.*)$/u;

/**
 * A piece line: `{anchor} label · x … y … w … h … · facts: words`, or a new piece's line with no anchor; `size`, the
 * slide's, which `x center` and `y middle` are figured from. A line that ends at the colon has its words, if any, on
 * the lines below it.
 */
export function pieceHeadOf(s: string, size?: SlideSize): PieceHead {
  const { anchor, rest: written } = anchorOf(s);
  // The words that name a connector by its ends may hold a colon or a dot of their own, in quotes.
  const lead = arrowLead(written);
  if (lead > 0) {
    const h = pieceHeadOf(`arrow${written.slice(lead)}`, size);
    const facts = [...h.label.split(" · ").slice(1), ...h.facts];
    return { ...h, anchor, label: written.slice(0, lead), kind: anchor === null ? "arrow" : null, facts };
  }
  const form = anchor === null && boxIn(written) !== null ? PLACED_FORM.exec(written) : null;
  const rest = form === null ? written : (form[1] ?? "");
  const at = boxIn(rest, size);
  const before = at === null ? rest : rest.slice(0, at.from);
  const ended = at === null ? "" : rest.slice(at.to);
  const after = /^[^:]*:\s*$/u.test(ended) ? ended.replace(/:\s*$/u, "") : ended;
  const colon = at === null ? before.indexOf(": ") : after.indexOf(": ");
  const bare = at === null && before.endsWith(":") && colon < 0;
  const headPart =
    at === null ? (colon < 0 ? before.replace(/:$/u, "") : before.slice(0, colon)) : before;
  const tailPart = at === null ? "" : colon < 0 ? after : after.slice(0, colon);
  const segments = headPart.split(" · ");
  const label = at === null ? (segments[0] ?? "") : headPart;
  const kind = anchor === null ? newKind(label.trim()) : null;
  // A picture's words are its image file's name, a drawing's its first line of SVG.
  const words = kind === "picture" ? lineTail : kind === "drawing" ? String : wordsIn;
  const text = colon < 0 ? (bare ? "" : null) : words((at === null ? before : after).slice(colon + 2));
  const badBox = at === null ? (segments.slice(1).find((x) => TRIED.test(x)) ?? null) : null;
  const facts = [
    ...(at === null ? segments.slice(1).filter((x) => x !== badBox) : []),
    ...tailPart.split(" · ").filter((x) => x !== ""),
  ];
  return {
    anchor,
    label: label.trim(),
    kind,
    box: at?.box ?? null,
    badBox,
    facts,
    text,
  };
}
