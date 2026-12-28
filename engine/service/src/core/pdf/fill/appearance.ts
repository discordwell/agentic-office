// A text, combo or list widget's normal appearance: a form XObject that draws the widget's own frame, then the value
// inside /Tx BMC in the /DA font, size and colour, clipped to the padded box, rotated by /MK /R. The frame is what the
// widget's current appearance draws outside its text, kept as the form drew it: a form that prints each box on the
// page and draws none in the widget would show two borders if /MK's were added. A kept frame that draws nothing still
// gets /MK's background inside the border's width, so what the page prints inside the box, such as a grey "mm/dd/yyyy"
// hint, stays hidden under the value, and the page's own frame shows once. A widget with no appearance to keep gets
// /MK's background and border. Checkboxes and radios are never drawn: their own appearances stay.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import { latin1Bytes } from "../objects/syntax.ts";
import {
  arrayOf,
  dictOf,
  keyOf,
  numOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfStream,
  refOf,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { at } from "../read/index.ts";
import { frameOf } from "./decode.ts";
import { textWidth, type DrawFont } from "./fonts.ts";
import {
  charsWithin,
  combCells,
  LEADING,
  lineTall,
  multiLine,
  PAD,
  pdfkitShows,
  singleLine,
  type Box,
  type Placed,
  type ViewerCut,
} from "./layout.ts";

/** What one widget draws: a single line, a comb's cells, wrapped lines, or a list's rows with the chosen marked. */
export type Drawing =
  /** red: a negative its number format shows in red, as Acrobat's AFNumber_Format colours it. */
  | { readonly kind: "text"; readonly text: string; readonly red?: boolean }
  | {
      readonly kind: "rows";
      readonly rows: readonly string[];
      readonly chosen: readonly number[];
    };

export const num = (n: number): string => {
  const r = Math.round(n * 1000) / 1000;
  return Object.is(r, -0) ? "0" : String(r);
};

function colorOps(hex: string | null, stroke: boolean): string | null {
  if (hex === null) return null;
  const [r, g, b] = [1, 3, 5].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255);
  return `${num(r ?? 0)} ${num(g ?? 0)} ${num(b ?? 0)} ${stroke ? "RG" : "rg"}`;
}

/** /DA's colour operator as written, else black. */
function daColor(da: string | null): string {
  const m = /((?:[-+]?\d*\.?\d+\s+){1,4})(g|rg|k)\b(?![\s\S]*\b(?:g|rg|k)\b)/u.exec(da ?? "");
  return m === null ? "0 g" : `${(m[1] ?? "").trim()} ${m[2] ?? "g"}`;
}

/** The border's width: /BS /W, else /Border's third number, else 1. */
function borderWidth(doc: ObjectDoc, widget: PdfValue | null): number {
  const bs = numOf(at(doc, at(doc, widget, "BS"), "W"));
  if (bs !== null) return bs;
  const border = arrayOf(at(doc, widget, "Border"));
  return numOf(border?.[2] ?? null) ?? 1;
}

/** The form's own width and height, and the matrix that turns it by /MK /R into the widget's rectangle. */
export function frame(w: WidgetModel): { box: Box; matrix: number[] | null } {
  const [x0, y0, x1, y1] = w.box;
  const width = Math.abs(x1 - x0);
  const height = Math.abs(y1 - y0);
  switch (w.look.rotate) {
    case 90:
      return { box: { w: height, h: width }, matrix: [0, 1, -1, 0, width, 0] };
    case 180:
      return { box: { w: width, h: height }, matrix: [-1, 0, 0, -1, width, height] };
    case 270:
      return { box: { w: height, h: width }, matrix: [0, -1, 1, 0, 0, height] };
    case 0:
      return { box: { w: width, h: height }, matrix: null };
  }
}

export function stringOf(font: DrawFont, codes: readonly number[]): string {
  if (font.twoByte) return `<${codes.map((c) => c.toString(16).padStart(4, "0")).join("")}>`;
  return literalOf(codes);
}

/** Bytes as a literal string: parentheses and backslashes escaped, a byte outside printable ASCII in octal. */
export function literalOf(bytes: readonly number[]): string {
  const body = bytes
    .map((c) => {
      if (c === 0x28 || c === 0x29 || c === 0x5c) return `\\${String.fromCharCode(c)}`;
      return c >= 0x20 && c < 0x7f ? String.fromCharCode(c) : `\\${c.toString(8).padStart(3, "0")}`;
    })
    .join("");
  return `(${body})`;
}

/** /MK's background and border, drawn in the widget's own space. */
export function chrome(
  doc: ObjectDoc,
  widget: PdfValue | null,
  w: WidgetModel,
  box: Box,
): string[] {
  const out: string[] = [];
  const bg = colorOps(w.look.fill, false);
  if (bg !== null) out.push(`q ${bg} 0 0 ${num(box.w)} ${num(box.h)} re f Q`);
  const bw = borderWidth(doc, widget);
  const bc = colorOps(w.look.border, true);
  if (bc !== null && bw > 0)
    out.push(
      `q ${bc} ${num(bw)} w ${num(bw / 2)} ${num(bw / 2)} ${num(box.w - bw)} ${num(box.h - bw)} re S Q`,
    );
  return out;
}

/** /MK's background inside the border's width, which leaves a frame the page prints around the box uncovered. */
function background(doc: ObjectDoc, widget: PdfValue | null, w: WidgetModel, box: Box): string[] {
  const bg = colorOps(w.look.fill, false);
  const bw = borderWidth(doc, widget);
  return bg === null
    ? []
    : [`q ${bg} ${num(bw)} ${num(bw)} ${num(box.w - 2 * bw)} ${num(box.h - 2 * bw)} re f Q`];
}

const near = (a: readonly (number | null)[], b: readonly number[]): boolean =>
  a.length === b.length && a.every((x, i) => x !== null && Math.abs(x - (b[i] ?? 0)) < 0.01);

/** The widget's current normal appearance less its text, when it is drawn in the space drawn here; else null. */
function keptFrame(
  doc: ObjectDoc,
  widget: PdfValue | null,
  box: Box,
  matrix: readonly number[] | null,
): { readonly ops: string; readonly resources: PdfDict | null } | null {
  const ref = refOf(dictOf(at(doc, widget, "AP"))?.get("N"));
  const stream = ref === null ? null : doc.get(ref);
  if (ref === null || stream?.t !== "stream") return null;
  const nums = (key: string): (number | null)[] | null =>
    arrayOf(keyOf(stream, key))?.map((v) => numOf(v)) ?? null;
  const identity = [1, 0, 0, 1, 0, 0];
  if (!near(nums("BBox") ?? [], [0, 0, box.w, box.h])) return null;
  if (!near(nums("Matrix") ?? identity, matrix ?? identity)) return null;
  const data = doc.decoded(ref);
  const frame = data instanceof Uint8Array ? frameOf(data) : null;
  if (frame === null) return null;
  return {
    ops: Array.from(frame, (b) => String.fromCharCode(b))
      .join("")
      .trim(),
    resources: dictOf(at(doc, stream, "Resources")),
  };
}

function rowsOf(
  font: DrawFont,
  box: Box,
  d: Extract<Drawing, { kind: "rows" }>,
  given: number,
): { size: number; runs: Placed[]; marks: string[]; from: number } {
  const size = given > 0 ? given : 12;
  const step = size * LEADING;
  const runs: Placed[] = [];
  const marks: string[] = [];
  // Scrolled as far as the first chosen row needs to show.
  const shows = Math.max(1, Math.floor((box.h - PAD) / step));
  const first = Math.min(...d.chosen);
  const from = Number.isFinite(first) && first >= shows ? Math.min(first, Math.max(0, d.rows.length - shows)) : 0;
  d.rows.slice(from).forEach((row, i) => {
    const top = box.h - PAD - i * step;
    if (top - step < 0 && i > 0) return;
    if (d.chosen.includes(from + i))
      marks.push(
        `0.6 0.75 0.85 rg ${num(PAD / 2)} ${num(top - step)} ${num(box.w - PAD)} ${num(step)} re f`,
      );
    const codes = font.encode(row).codes;
    runs.push({ text: row, codes, x: PAD, y: top - (font.ascent * size) / 1000 });
  });
  return { size, runs, marks, from };
}

const tenth = (n: number): number => Math.round(n * 10) / 10;

/**
 * What a drawn value leaves out of its box, in its words, or null when all of it shows: a multiline field's lines
 * whose descent falls below the clip, one line taller than the clip, or the end of one line wider than the room inside
 * the padding. It happens when a fixed size in /DA shrunk to 70% still does not fit, or an automatic size at 4 pt.
 */
function cutOf(
  font: DrawFont,
  box: Box,
  multiline: boolean,
  placed: { readonly size: number; readonly runs: readonly Placed[] },
): string | null {
  const { size, runs } = placed;
  const said = (shown: string, cut: string): string =>
    `the box shows ${JSON.stringify(shown)} at ${tenth(size)} pt, the size drawn; ${JSON.stringify(cut)} is cut off`;
  if (multiline) {
    const fits = (r: Placed): boolean => r.y + (font.descent * size) / 1000 >= PAD / 2 - 0.05;
    const shown = runs.filter(fits).map((r) => r.text);
    const cut = runs.filter((r) => !fits(r)).map((r) => r.text);
    return cut.length === 0 ? null : said(shown.join(" "), cut.join(" "));
  }
  const run = runs[0];
  if (run === undefined) return null;
  if (size > lineTall(font, box) + 0.05)
    return `it is a box of one line too low for it at ${tenth(size)} pt, the size drawn: ${JSON.stringify(run.text)} is cut through its top and foot`;
  const room = box.w - 2 * PAD;
  if (textWidth(font, run.codes, size) <= room + 0.05) return null;
  // A line wider than its room starts at the left: the characters that end inside the room show.
  const chars = Array.from(run.text);
  const n = charsWithin(font, run.text, size, room);
  return `it is a box of one line: ${said(chars.slice(0, n).join(""), chars.slice(n).join(""))}`;
}

/** What PDFKit leaves out of a value this drawing shows whole, when no size down to the floor shows it in both. */
function viewerCutOf(
  font: DrawFont,
  box: Box,
  text: string,
  multiline: boolean,
  at: ViewerCut | null,
): string | null {
  if (at === null) return null;
  const { shown, cut } = pdfkitShows(font, box, text, at.at, multiline);
  if (cut === "") return null;
  const where = "in viewers that lay the value out themselves, such as Apple Preview,";
  const none = `and no size down to ${tenth(at.least)} pt shows it whole there`;
  if (shown === "")
    return `${where} the box is too low for a line at ${Math.round(at.at)} pt, so ${JSON.stringify(cut)} is cut through the middle or not drawn at all, whatever its length, ${none}`;
  return `${where} the box shows ${JSON.stringify(shown)} at ${Math.round(at.at)} pt; ${JSON.stringify(cut)} is cut off, ${none}`;
}

/**
 * The runs a field's drawing places, at the size it is drawn, what of it the box does not show here or in PDFKit, and
 * whether that size goes into the widget's /DA.
 */
export function place(
  font: DrawFont,
  field: FieldModel,
  w: WidgetModel,
  d: Drawing,
  rules: readonly number[] = [],
): {
  size: number;
  runs: Placed[];
  marks: string[];
  box: Box;
  cut: string | null;
  store: boolean;
  /** The first row that a list shows. */
  from?: number;
} {
  const framed = frame(w).box;
  // A combo's text stops short of the arrow PDFKit and PDFium draw at its right end, a square of its height.
  const box =
    field.kind === "combo" ? { w: Math.max(1, framed.w - framed.h), h: framed.h } : framed;
  const given = w.look.size;
  if (d.kind === "rows") return { ...rowsOf(font, box, d, given), box, cut: null, store: false };
  const cells = field.flags.comb && field.maxLen !== null && field.maxLen > 0 ? field.maxLen : null;
  if (cells !== null)
    return { ...combCells(font, box, d.text, given, cells), marks: [], box, cut: null };
  const multiline = field.flags.multiline;
  const placed = multiline
    ? multiLine(font, box, d.text, given, w.look.quadding, rules)
    : singleLine(font, box, d.text, given, w.look.quadding);
  const cut =
    cutOf(font, box, multiline, placed) ??
    viewerCutOf(font, box, d.text, multiline, placed.viewerCut);
  return { size: placed.size, runs: placed.runs, marks: [], box, cut, store: placed.store };
}

/** The field as drawn once it wraps (fit.ts). */
export const wrapping = (field: FieldModel): FieldModel => ({
  ...field,
  flags: { ...field.flags, multiline: true },
});

/** The widget's new /AP /N stream, the size its text is drawn at, and what place says of it. */
export function appearance(
  doc: ObjectDoc,
  widget: PdfValue | null,
  field: FieldModel,
  w: WidgetModel,
  font: DrawFont,
  d: Drawing,
  rules: readonly number[] = [],
): {
  readonly stream: PdfValue;
  readonly size: number;
  readonly cut: string | null;
  readonly store: boolean;
  /** How many lines of text it draws. */
  readonly lines: number;
  readonly box: Box;
  /** The first row that a list shows. */
  readonly from: number;
} {
  const { box, matrix } = frame(w);
  const { size, runs, marks, cut, store, from = 0 } = place(font, field, w, d, rules);
  const text = runs.map((r) => `1 0 0 1 ${num(r.x)} ${num(r.y)} Tm ${stringOf(font, r.codes)} Tj`);
  const kept = keptFrame(doc, widget, box, matrix);
  const content = [
    ...(kept === null
      ? chrome(doc, widget, w, box)
      : kept.ops === ""
        ? background(doc, widget, w, box)
        : [kept.ops]),
    "/Tx BMC",
    "q",
    `${num(PAD / 2)} ${num(PAD / 2)} ${num(box.w - PAD)} ${num(box.h - PAD)} re W n`,
    ...marks,
    "BT",
    `/${font.name} ${num(size)} Tf ${d.kind === "text" && d.red === true ? "1 0 0 rg" : daColor(w.look.da)}`,
    ...text,
    "ET",
    "Q",
    "EMC",
  ].join("\n");
  // The frame draws no text, so its own fonts are not kept; anything else it uses is.
  const others = [...(kept?.resources ?? [])].filter(([k]) => k !== "Font");
  const resources = pdfDict([...others, ["Font", pdfDict([[font.name, font.entry]])]]);
  const stream = formLook(box, matrix, resources, content);
  return { stream, size, cut, store, lines: runs.length, box, from };
}

/** A look of `box`, turned by `matrix` into the widget's rectangle, that draws `content` with `resources`. */
export function formLook(
  box: Box,
  matrix: readonly number[] | null,
  resources: PdfValue,
  content: string,
): PdfValue {
  return pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, box.w, box.h].map(pdfNum))],
      ...(matrix === null ? [] : [["Matrix", pdfArray(matrix.map(pdfNum))] as [string, PdfValue]]),
      ["Resources", resources],
    ],
    latin1Bytes(content),
  );
}

/** The widget's /AP with /N set to `n`, its other appearances kept. */
export function withNormal(doc: ObjectDoc, widget: PdfValue | null, n: PdfValue): PdfValue {
  const old = dictOf(at(doc, widget, "AP"));
  const kept = [...(old ?? new Map<string, PdfValue>())].filter(([k]) => k !== "N");
  return pdfDict([["N", n], ...kept]);
}
