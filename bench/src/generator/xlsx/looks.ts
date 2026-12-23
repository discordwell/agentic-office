// A book's own looks (XStyle, XDxf): each distinct one becomes styles.xml entries after the fixed table's, numbered in
// order of first use as the sheets are written, so a book that uses none writes the fixed table alone.
import { escAttr } from "../../reference/xml.ts";
import type { XDxf, XStyle } from "./book.ts";

/** What the fixed table holds before a book's own entries (styles.ts). */
export interface Base {
  readonly fonts: number;
  readonly fills: number;
  readonly borders: number;
  readonly xfs: number;
  readonly dxfs: number;
  /** The first custom number format id free after the table's. */
  readonly numFmt: number;
}

const BUILTIN_FORMATS: Readonly<Record<string, number>> = {
  General: 0,
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 9,
  "0.00%": 10,
  "m/d/yyyy": 14,
  "d-mmm-yy": 15,
  "@": 49,
};

const rgb = (hex: string): string => `FF${hex.toUpperCase()}`;
const line = (side: string, on: boolean): string =>
  on ? `<${side} style="thin"><color indexed="64"/></${side}>` : `<${side}/>`;

function fontXml(f: NonNullable<XStyle["font"]>): string {
  const name = f.name ?? "Calibri";
  const color = f.color === undefined ? '<color theme="1"/>' : `<color rgb="${rgb(f.color)}"/>`;
  const scheme = name === "Calibri" ? '<scheme val="minor"/>' : "";
  return `<font>${f.bold === true ? "<b/>" : ""}${f.italic === true ? "<i/>" : ""}<sz val="${f.size ?? 11}"/>${color}<name val="${escAttr(name)}"/><family val="2"/>${scheme}</font>`;
}

/** One table of entries, deduplicated by their XML. */
class Table {
  readonly items: string[] = [];
  readonly #at = new Map<string, number>();
  readonly first: number;
  constructor(first: number) {
    this.first = first;
  }
  of(xml: string): number {
    const hit = this.#at.get(xml);
    if (hit !== undefined) return hit;
    this.#at.set(xml, this.first + this.items.length);
    this.items.push(xml);
    return this.first + this.items.length - 1;
  }
}

export class Looks {
  readonly #fonts: Table;
  readonly #fills: Table;
  readonly #borders: Table;
  readonly #xfs: Table;
  readonly #dxfs: Table;
  readonly #formats: Table;

  constructor(base: Base) {
    this.#fonts = new Table(base.fonts);
    this.#fills = new Table(base.fills);
    this.#borders = new Table(base.borders);
    this.#xfs = new Table(base.xfs);
    this.#dxfs = new Table(base.dxfs);
    this.#formats = new Table(base.numFmt);
  }

  #format(code: string): number {
    const builtin = BUILTIN_FORMATS[code];
    return builtin ?? this.#formats.of(code);
  }

  /** The cellXfs index of a look. */
  xf(s: XStyle): number {
    const numFmt = s.numFmt === undefined ? 0 : this.#format(s.numFmt);
    const font = s.font === undefined ? 0 : this.#fonts.of(fontXml(s.font));
    const fill =
      s.fill === undefined
        ? 0
        : this.#fills.of(
            `<fill><patternFill patternType="solid"><fgColor rgb="${rgb(s.fill)}"/><bgColor indexed="64"/></patternFill></fill>`,
          );
    const b = s.border;
    const border =
      b === undefined
        ? 0
        : this.#borders.of(
            `<border>${line("left", b === "thin")}${line("right", b === "thin")}${line("top", b !== "bottom")}${line("bottom", b !== "top")}<diagonal/></border>`,
          );
    const applies = [
      numFmt === 0 ? "" : ' applyNumberFormat="1"',
      font === 0 ? "" : ' applyFont="1"',
      fill === 0 ? "" : ' applyFill="1"',
      border === 0 ? "" : ' applyBorder="1"',
    ].join("");
    const align =
      s.align === undefined && s.vertical === undefined && s.wrap !== true
        ? ""
        : `<alignment${s.align === undefined ? "" : ` horizontal="${s.align}"`}${s.vertical === undefined ? "" : ` vertical="${s.vertical}"`}${s.wrap === true ? ' wrapText="1"' : ""}/>`;
    const head = `<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${applies}`;
    return this.#xfs.of(align === "" ? `${head}/>` : `${head} applyAlignment="1">${align}</xf>`);
  }

  /** The dxfs index of a conditional format's look. */
  dxf(d: XDxf): number {
    const font =
      d.color === undefined && d.bold !== true
        ? ""
        : `<font>${d.bold === true ? "<b/>" : ""}${d.color === undefined ? "" : `<color rgb="${rgb(d.color)}"/>`}</font>`;
    const fill =
      d.fill === undefined
        ? ""
        : `<fill><patternFill><bgColor rgb="${rgb(d.fill)}"/></patternFill></fill>`;
    return this.#dxfs.of(`<dxf>${font}${fill}</dxf>`);
  }

  /** The entries after the table's, by element, in the order styles.xml lists them. */
  extra(): {
    readonly numFmts: readonly (readonly [number, string])[];
    readonly fonts: readonly string[];
    readonly fills: readonly string[];
    readonly borders: readonly string[];
    readonly xfs: readonly string[];
    readonly dxfs: readonly string[];
  } {
    return {
      numFmts: this.#formats.items.map((c, i) => [this.#formats.first + i, c] as const),
      fonts: this.#fonts.items,
      fills: this.#fills.items,
      borders: this.#borders.items,
      xfs: this.#xfs.items,
      dxfs: this.#dxfs.items,
    };
  }
}
