// What a reader sees of a block beside its words, as named values: each through its styles, so that two files that show
// it alike have one look, however either wrote it, and a value that differs has its name and its words ("space after",
// "6 pt"). A property no value here reads stands under its element's name in its canonical markup, told by name alone.
import type { OpenDocument } from "@agentic-office/contracts";
import { altLabel, scriptFont, scriptsTold } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, partStamp, relationshipsOf } from "../opc/index.ts";
import { numberingOf } from "../projection/describe.ts";
import { removes } from "../revisions/read/shape.ts";
import {
  borderOf,
  cellFill,
  cellParaProps,
  drawnIn,
  edgeOf,
  effectiveProps,
  langOf,
  listLevel,
  mergePara,
  paragraphStyleName,
  readBorders,
  readStops,
  stopsOver,
  styleChain,
  styleBorders,
  styleParaProps,
  styleStops,
  tableStyleName,
  textSlot,
  type Edge,
  type ParaProps,
  type RunProps,
} from "../styles/index.ts";
import {
  attr,
  child,
  children,
  fieldName,
  evenAndOddPages,
  gridWidths,
  namedPart,
  related,
  setupOf,
  type Named,
  type ObjectPiece,
  type Piece,
  type Story,
  type WCell,
  type WDoc,
  type WPara,
  type WRow,
  type WTable,
} from "../wml/index.ts";
import { descendant } from "../wml/objects.ts";
import { attributesOf, textContent } from "../xml/index.ts";
import { canonical } from "./format.ts";

/** Values by name. One of a property nothing here reads has a name that starts with "~", and markup for its value. */
export type Look = ReadonlyMap<string, string>;
/** Words that share a look; an object is one, its words its token. */
export interface Stretch {
  readonly words: string;
  readonly look: Look;
}
export interface ParaLook {
  readonly own: Look;
  readonly words: readonly Stretch[];
}

/** The story a block stands in, and what its look is read through. */
export interface LookIn {
  readonly doc: OpenDocument;
  readonly wdoc: WDoc;
  readonly story: Story;
}

const pt = (twips: number): string => `${String(Math.round(twips / 2) / 10)} pt`;
const put = (out: Map<string, string>, name: string, value: string | undefined, usual = ""): void => {
  if (value !== undefined && value !== usual) out.set(name, value);
};

const RUN_READ: ReadonlySet<string> = new Set(
  "rStyle rFonts b bCs i iCs strike dstrike vanish color sz szCs highlight u vertAlign cs rtl lang noProof webHidden specVanish ins del moveFrom moveTo rPrChange".split(" ").map((x) => `w:${x}`),
);
const RUN_NAMES: Readonly<Record<string, string>> = {
  "w:caps": "all capitals",
  "w:smallCaps": "small capitals",
  "w:spacing": "letter spacing",
  "w:kern": "kerning",
  "w:position": "raised or lowered words",
  "w:w": "letter width",
  "w:shd": "shading of words",
  "w:bdr": "border of words",
};
const PARA_READ: ReadonlySet<string> = new Set(
  "pStyle numPr spacing keepNext keepLines pageBreakBefore jc bidi pBdr shd ind tabs outlineLvl rPr sectPr pPrChange cnfStyle suppressAutoHyphens autoSpaceDE autoSpaceDN adjustRightInd snapToGrid overflowPunct topLinePunct kinsoku wordWrap textAlignment widowControl suppressLineNumbers contextualSpacing".split(" ").map((x) => `w:${x}`),
);
const PARA_NAMES: Readonly<Record<string, string>> = {
  "w:framePr": "frame",
  "w:textDirection": "text direction",
};

/** The properties of an element that `read` does not name, each by its words or its element. */
function others(n: Named, pr: number, read: ReadonlySet<string>, names: Readonly<Record<string, string>>, out: Map<string, string>): void {
  if (pr < 0) return;
  for (const c of children(n, pr)) {
    const name = n.name[c] ?? "";
    // One switched off says no more than one that is not there.
    if (children(n, c).length === 0 && /^(?:0|false|off|none)$/u.test(attr(n, c, "w", "val") ?? "")) continue;
    if (!read.has(name)) put(out, `~${names[name] ?? "other formatting"}`, `${out.get(`~${names[name] ?? "other formatting"}`) ?? ""}${canonical(n, c)}`);
  }
}

const inkOf = (c: string | undefined): string => (c === undefined || /^#?(?:auto|000000)$/iu.test(c) ? "auto" : c.replace("#", "").toUpperCase());
const VERT = { sup: "superscript", sub: "subscript", base: "on the line" } as const;

/** The look of a run, or of no run in particular: `props` its effective properties, `text` its words, whose scripts have a font each. */
function runLook(wdoc: WDoc, n: Named | null, run: number, props: RunProps, rStyle: string | null, text: string): Look {
  const out = new Map<string, string>();
  const scripts = scriptsTold(text, props);
  for (const s of scripts) put(out, scripts.length < 2 || s === "latin" ? "font" : scriptFont(s), drawnIn(props, s));
  put(out, "size", `${String(Number(props.sz ?? "20") / 2)} pt`);
  put(out, "bold", props.b === true ? "bold" : undefined);
  put(out, "italic", props.i === true ? "italic" : undefined);
  put(out, "underlined", props.u === true ? "underlined" : undefined);
  put(out, "struck", props.s === true ? "struck through" : undefined);
  put(out, "double struck", props.dstrike === true ? "double struck through" : undefined);
  put(out, "place", VERT[props.vert ?? "base"], "on the line");
  put(out, "hidden", props.vanish === true ? "hidden" : undefined);
  put(out, "colour", inkOf(props.color), "auto");
  put(out, "highlight", props.highlight, "none");
  put(out, "language", langOf(props, textSlot(text)));
  if (rStyle !== null) put(out, "character style", wdoc.sheet.byId.get(rStyle)?.name ?? rStyle);
  const rPr = n?.name[run] === "w:r" ? child(n, run, "w:rPr") : -1;
  if (n !== null && rPr >= 0) {
    const u = child(n, rPr, "w:u");
    const line = u < 0 ? undefined : attr(n, u, "w", "val");
    const ink = u < 0 ? "auto" : inkOf(attr(n, u, "w", "color"));
    const more = [...(line === undefined || line === "single" ? [] : [line]), ...(ink === "auto" ? [] : [ink])];
    if (props.u === true && more.length > 0) out.set("underlined", `underlined (${more.join(", ")})`);
    others(n, rPr, RUN_READ, RUN_NAMES, out);
  }
  return out;
}

const EMU = 12_700;
/** What an object shows beside its label: the picture's own bytes, its size, where it floats, a chart's figures. */
function objectLook({ doc, wdoc, story }: LookIn, p: ObjectPiece): Look {
  const out = new Map<string, string>();
  const n = story.named;
  const extent = descendant(n, p.el, "wp:extent");
  if (extent >= 0) {
    const [w, h] = ["cx", "cy"].map((a) => Math.round(Number(attr(n, extent, "", a) ?? 0) / EMU));
    out.set("size", `${String(w)} × ${String(h)} pt`);
  } else {
    // An older drawing says it in its shape's style.
    const shape = descendant(n, p.el, "v:shape");
    const style = shape < 0 ? "" : (attr(n, shape, "", "style") ?? "");
    const [w, h] = ["width", "height"].map((x) => new RegExp(`(?:^|;)${x}:([\\d.]+)pt`, "u").exec(style)?.[1]);
    if (w !== undefined && h !== undefined) out.set("size", `${String(Math.round(Number(w)))} × ${String(Math.round(Number(h)))} pt`);
  }
  const rels = relationshipsOf(doc, story.part);
  const end = n.t.pair[p.el] ?? p.el;
  const shown: string[] = [];
  const places: string[] = [];
  for (let i = p.el; i < end; i++) {
    const name = n.name[i] ?? "";
    if (name === "wp:positionH" || name === "wp:positionV")
      places.push(`${attr(n, i, "", "relativeFrom") ?? ""} ${String(Math.round(Number(textContent(n.t, i).trim() || 0) / EMU)) === "NaN" ? textContent(n.t, i).trim() : String(Math.round(Number(textContent(n.t, i).trim() || 0) / EMU))}`);
    else if (name === "a:srcRect") put(out, "~cut of the picture", attributesOf(n.t, i).map((a) => `${a.name}=${a.raw}`).join());
    else if (name === "a:xfrm") put(out, "turned", attr(n, i, "", "rot") === undefined ? undefined : `${String(Math.round(Number(attr(n, i, "", "rot")) / 60_000))}°`, "0°");
    else if (/^(?:wps|pic):spPr$/u.test(name)) for (const c of children(n, i)) if (/^a:(?:solidFill|gradFill|noFill|ln)$/u.test(n.name[c] ?? "")) out.set("~fill or line of the object", `${out.get("~fill or line of the object") ?? ""}${canonical(n, c)}`);
    for (const [ns, a] of [["r", "embed"], ["r", "link"], ["r", "id"]] as const) {
      const rel = attr(n, i, ns, a);
      const to = rel === undefined ? undefined : rels.find((r) => r.id === rel);
      if (to !== undefined) shown.push(to.part === null ? to.target : (partStamp(doc, to.part) ?? digestOf(doc, to.part)));
    }
  }
  if (places.length > 0) out.set("~place on the page", places.join(", "));
  const inner = p.inner.flatMap((b) => (b.k === "p" ? [b] : []));
  if (inner.length > 0) out.set("~look of the words in it", inner.map((q) => [keyOf(ownLook({ doc, wdoc, story }, q)), ...stretches({ doc, wdoc, story }, q.pieces).map((x) => keyOf(x.look))].join()).join());
  if (shown.length > 0) out.set(`~${p.construct.startsWith("chart") ? "the chart" : "the picture"}`, shown.join(" "));
  if (p.alt !== null) put(out, "alt text", altLabel(p.alt));
  return out;
}
const digestOf = (doc: OpenDocument, part: PartName): string => packagePart(doc, part)?.xml?.text ?? part;

/** Fields whose result is worked out each time the file is shown or printed, whatever the file holds for it. */
const SHOWN_ANEW: ReadonlySet<string> = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION", "DATE", "TIME", "FILENAME", "PRINTDATE", "SAVEDATE", "NUMWORDS", "NUMCHARS"]);

/** The words of a paragraph with their looks, as they read with every pending change accepted. */
function stretches(at: LookIn, pieces: readonly Piece[]): Stretch[] {
  const out: { words: string; look: Look; key: string }[] = [];
  const add = (words: string, look: Look): void => {
    const key = keyOf(look);
    const last = out.at(-1);
    if (last?.key === key) last.words += words;
    else out.push({ words, look, key });
  };
  const n = at.story.named;
  const memo = new Map<string, Look>();
  const walk = (some: readonly Piece[], link: string): void => {
    for (const p of some) {
      if (p.k === "mark") continue;
      if (p.k === "link") {
        walk(p.children, p.target);
        continue;
      }
      if (p.k === "control") {
        if (!removes(p.revs)) walk(p.children, link);
        continue;
      }
      if (p.k === "field") {
        if (removes(p.revs)) continue;
        const name = fieldName(p.instr);
        if (SHOWN_ANEW.has(name)) add(`⟦${name}⟧`, new Map());
        else walk(p.result, link);
        continue;
      }
      if (removes(p.revs)) continue;
      if (p.k === "object") {
        add(`⟦${p.note === null ? p.construct : p.note.kind}⟧`, objectLook(at, p));
        continue;
      }
      const text = p.k === "text" ? p.text : p.k === "tab" ? "⇥" : "↵";
      const rPr = n.name[p.run] === "w:r" ? child(n, p.run, "w:rPr") : -1;
      const own = rPr < 0 ? "" : n.t.source.slice(n.t.start[rPr], n.t.start[n.t.pair[rPr] ?? rPr]);
      const key = `${own}\u0000${link}\u0000${scriptsTold(text, p.props).join()}\u0000${textSlot(text)}`;
      let look = memo.get(key);
      if (look === undefined) {
        const made = new Map(runLook(at.wdoc, n, p.run, p.props, p.rStyle, text));
        if (link !== "") made.set("link to", link);
        memo.set(key, (look = made));
      }
      add(text, look);
    }
  };
  walk(pieces, "");
  return out.map(({ words, look }) => ({ words, look }));
}

/** The look of words and of a paragraph of a style that set nothing themselves. */
export function plainLook(wdoc: WDoc, pStyle: string | null, rStyle: string | null, cell: WPara["cell"] = undefined): Look {
  const { sheet } = wdoc;
  const id = pStyle ?? sheet.defaultParagraph;
  const out = new Map(runLook(wdoc, null, -1, effectiveProps(sheet, id, rStyle, {}, cell ?? null), rStyle, "a"));
  valuesOf(cell === undefined ? styleParaProps(sheet, id) : cellParaProps(sheet, cell.style, id), out);
  return out;
}

/** The look of each run of a paragraph, by its element, a pending deletion's too. */
export function runLooks({ wdoc, story }: LookIn, p: WPara): Map<number, Look> {
  const out = new Map<number, Look>();
  const walk = (some: readonly Piece[]): void => {
    for (const x of some) {
      if (x.k === "mark") continue;
      if (x.k === "link" || x.k === "control") walk(x.children);
      else if (x.k === "field") walk(x.result);
      else if (!out.has(x.run)) out.set(x.run, runLook(wdoc, story.named, x.run, x.props, x.rStyle, x.k === "text" ? x.text : ""));
    }
  };
  walk(p.pieces);
  return out;
}

const alignWords = (p: ParaProps): string => {
  const align = edgeOf(p.align ?? "left", p.bidi);
  return { start: "left", end: "right", center: "centered", both: "justified" }[align] ?? align;
};

/** A paragraph's values as its properties give them, through its styles. */
function valuesOf(props: ParaProps, out: Map<string, string>): void {
  put(out, "alignment", alignWords(props), "left");
  put(out, "indent", pt(props.left ?? 0), "0 pt");
  put(out, "right indent", pt(props.right ?? 0), "0 pt");
  put(out, "first line", pt(props.first ?? 0), "0 pt");
  put(out, "space before", pt(props.before ?? 0), "0 pt");
  put(out, "space after", pt(props.after ?? 0), "0 pt");
  const rule = props.lineRule ?? "auto";
  if (props.line !== undefined)
    put(out, "line spacing", rule === "auto" ? String(Math.round((props.line / 240) * 100) / 100) : `${rule === "exact" ? "exactly" : "at least"} ${pt(props.line)}`, "1");
  put(out, "keep with next", props.keepNext === true ? "on" : undefined);
  put(out, "keep lines together", props.keepLines === true ? "on" : undefined);
  put(out, "page break before", props.pageBreak === true ? "on" : undefined);
  put(out, "~space between paragraphs of one style", props.close === true ? "none" : undefined);
  put(out, "right to left", props.bidi === true ? "on" : undefined);
  const edge = borderOf(props);
  if (edge.sides !== "none") out.set("border", inkOf(edge.color) === "auto" ? edge.sides : `${edge.sides} in ${edge.color}`);
  put(out, "shading", props.fill?.replace("#", ""), "none");
}

/** A paragraph's own look: its style, its list, and each value it has through them. */
export function ownLook({ wdoc, story }: LookIn, p: WPara): Look {
  const out = new Map<string, string>();
  const { sheet } = wdoc;
  const n = story.named;
  const pStyle = p.styleId ?? sheet.defaultParagraph;
  const styled = p.cell === undefined ? styleParaProps(sheet, pStyle) : cellParaProps(sheet, p.cell.style, pStyle);
  const num = numberingOf(wdoc, p, pStyle);
  const level = num === null ? undefined : listLevel(wdoc.numbering, sheet, num.numId, num.ilvl);
  put(out, "style", paragraphStyleName(sheet, p.styleId));
  if (num !== null) {
    out.set("list level", String(num.ilvl + 1));
    if (level !== undefined) out.set("numbers", level.fmt === "bullet" ? `bullet ${bulletOf(level.text)}` : `${level.fmt} ${level.text}`);
  }
  // Said once more, what the style says already is nothing of its own.
  const ofStyle = styleChain(sheet, pStyle).findLast((s) => s.outlineLvl !== null)?.outlineLvl ?? 9;
  if (p.outlineLvl !== null && p.outlineLvl !== ofStyle && p.outlineLvl < 9) out.set("outline level", String(p.outlineLvl + 1));
  valuesOf(mergePara(mergePara(styled, level?.indent ?? {}), p.para), out);
  const pPr = child(n, p.at, "w:pPr");
  const stops = stopsOver(styleStops(sheet, pStyle), readStops(n, pPr));
  if (stops.length > 0) out.set("tab stops", stops.map((s) => `${pt(s.pos)}${s.val === "left" ? "" : ` ${s.val}`}`).join(", "));
  const tabs = pPr < 0 ? -1 : child(n, pPr, "w:tabs");
  if (tabs >= 0) put(out, "~leaders of the tab stops", children(n, tabs).flatMap((c) => attr(n, c, "w", "leader") ?? []).filter((x) => x !== "none").join());
  const edges = pPr < 0 ? -1 : child(n, pPr, "w:pBdr");
  if (edges >= 0 && out.has("border")) out.set("~border", canonical(n, edges));
  others(n, pPr, PARA_READ, PARA_NAMES, out);
  return out;
}

/** What the file gives all text that no style says otherwise of, named as a style beside them. */
export const DEFAULTS = "Document defaults";

/** The look of each paragraph style, by its name: what its paragraphs have that set nothing themselves. */
export function styleLooks(doc: OpenDocument, wdoc: WDoc): Map<string, Look> {
  const { sheet } = wdoc;
  const out = new Map<string, Look>();
  const all = new Map(runLook(wdoc, null, -1, effectiveProps(sheet, null, null, {}), null, "a"));
  valuesOf(sheet.paraDefaults, all);
  out.set(DEFAULTS, all);
  // The Normal that a file leaves out looks as its defaults do.
  if (sheet.defaultParagraph === null) out.set("Normal", new Map(all));
  const n = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "styles"));
  const defined = new Map((n === null ? [] : children(n, n.t.root)).flatMap((c) => (n?.name[c] === "w:style" ? [[attr(n, c, "w", "styleId") ?? "", c] as const] : [])));
  for (const s of sheet.byId.values()) {
    const el = defined.get(s.id) ?? -1;
    if (s.type === "table" && n !== null && el >= 0) {
      const own = children(n, el).filter((c) => /^w:(?:pPr|rPr|tblPr|trPr|tcPr|tblStylePr)$/u.test(n.name[c] ?? ""));
      out.set(tableStyleName(sheet, s.id), new Map([["~look of its tables", own.map((c) => canonical(n, c)).join("")]]));
    }
    if (s.type !== "paragraph") continue;
    const look = new Map(runLook(wdoc, null, -1, effectiveProps(sheet, s.id, null, {}), null, "a"));
    valuesOf(styleParaProps(sheet, s.id), look);
    if (n !== null && el >= 0) {
      others(n, child(n, el, "w:rPr"), RUN_READ, RUN_NAMES, look);
      others(n, child(n, el, "w:pPr"), PARA_READ, PARA_NAMES, look);
    }
    out.set(paragraphStyleName(sheet, s.id), look);
  }
  return out;
}
/** A bullet of a symbol font is a character of no meaning elsewhere: programs write one bullet by several. */
const bulletOf = (text: string): string => (/^[\u{F000}-\u{F0FF}•·●▪■◦o]$/u.test(text) ? "•" : text);

export function paraLook(at: LookIn, p: WPara): ParaLook {
  const words = stretches(at, p.pieces);
  const own = new Map(ownLook(at, p));
  if (words.length === 0) {
    // Its mark gives a paragraph with no words its height.
    const mark = effectiveProps(at.wdoc.sheet, p.styleId ?? at.wdoc.sheet.defaultParagraph, null, p.markProps);
    put(own, "size", `${String(Number(mark.sz ?? "20") / 2)} pt`);
  }
  return { own, words };
}

const drawn = (e: Edge | undefined): string | null =>
  e === undefined || e.val === "nil" || e.val === "none" ? null : `${e.val} ${String((e.sz ?? 0) / 8)} pt ${inkOf(e.color ?? undefined)}`;

/** The lines round a cell as they are drawn: its own, else its table's, else its table's style's. */
function edgesOf({ wdoc, story: { named: n } }: LookIn, c: WCell, r: WRow, t: WTable): string {
  const own = readBorders(n, child(n, child(n, c.at, "w:tcPr"), "w:tcBorders"));
  const table = { ...styleBorders(wdoc.sheet, t.styleId), ...readBorders(n, child(n, child(n, t.at, "w:tblPr"), "w:tblBorders")) };
  const [row, col] = [t.rows.indexOf(r), r.cells.indexOf(c)];
  const of: readonly (readonly ["top" | "left" | "bottom" | "right", boolean, "insideH" | "insideV"])[] = [
    ["top", row === 0, "insideH"],
    ["left", col === 0, "insideV"],
    ["bottom", row === t.rows.length - 1, "insideH"],
    ["right", col === r.cells.length - 1, "insideV"],
  ];
  return of.flatMap(([side, outer, inside]) => {
    const line = drawn(own[side] ?? table[outer ? side : inside]);
    return line === null ? [] : [`${side} ${line}`];
  }).join(", ");
}

export function cellLook(at: LookIn, c: WCell, r: WRow, t: WTable): Look {
  const n = at.story.named;
  const out = new Map<string, string>();
  put(out, "shading", cellFill(n, c.at), "none");
  if (c.span > 1) out.set("columns covered", String(c.span));
  if (c.vmerge !== null) out.set("joined downwards", c.vmerge === "restart" ? "begins" : "goes on");
  put(out, "lines", edgesOf(at, c, r, t));
  const pr = child(n, c.at, "w:tcPr");
  if (pr >= 0) {
    put(out, "vertical alignment", attr(n, child(n, pr, "w:vAlign"), "w", "val"), "top");
    if (child(n, pr, "w:tcMar") >= 0) out.set("~margins of the cell", canonical(n, child(n, pr, "w:tcMar")));
    put(out, "text direction", attr(n, child(n, pr, "w:textDirection"), "w", "val"), "lrTb");
  }
  return out;
}

export function rowLook(r: WRow): Look {
  const out = new Map<string, string>();
  if (r.height !== null) out.set("height", `${r.height.rule === "exact" ? "exactly" : "at least"} ${String(r.height.points)} pt`);
  put(out, "header row", r.header ? "on" : undefined);
  put(out, "kept on one page", r.whole ? "on" : undefined);
  return out;
}

export function tableLook({ wdoc, story: { named: n } }: LookIn, t: WTable): Look {
  const out = new Map<string, string>();
  put(out, "table style", tableStyleName(wdoc.sheet, t.styleId));
  const widths = gridWidths(n, t.at);
  if (widths.length > 0) out.set("column widths", widths.map((w) => String(Math.round(w / 20))).join(", "));
  const pr = child(n, t.at, "w:tblPr");
  if (pr >= 0) {
    put(out, "alignment", attr(n, child(n, pr, "w:jc"), "w", "val"), "left");
    const ind = attr(n, child(n, pr, "w:tblInd"), "w", "w");
    if (ind !== undefined) put(out, "indent of the table", pt(Number(ind)), "0 pt");
    put(out, "fixed columns", attr(n, child(n, pr, "w:tblLayout"), "w", "type") === "fixed" ? "on" : undefined);
    if (child(n, pr, "w:tblpPr") >= 0) out.set("floating", "on");
    const wide = child(n, pr, "w:tblW");
    if (wide >= 0 && attr(n, wide, "w", "type") !== "auto") put(out, "~width of the table", `${attr(n, wide, "w", "type") ?? "dxa"} ${attr(n, wide, "w", "w") ?? ""}`, "dxa 0");
    for (const [name, el] of [["~margins of the cells", "w:tblCellMar"], ["~shading of the table", "w:shd"]] as const)
      if (child(n, pr, el) >= 0) out.set(name, canonical(n, child(n, pr, el)));
  }
  return out;
}

/** A section's pages. Its headers and footers have lines of their own. */
export function pagesLook({ doc, wdoc, story: { named: n } }: LookIn, sect: number): Look {
  const out = new Map<string, string>();
  const s = setupOf(n, sect);
  const points = (twips: number): string => String(Math.round(twips / 20));
  out.set("paper", `${points(s.width)} × ${points(s.height)} pt`);
  for (const side of ["top", "right", "bottom", "left"] as const) out.set(`${side} margin`, `${points(s.margins[side])} pt`);
  put(out, "columns", String(s.columns), "1");
  put(out, "starts", s.start, "nextPage");
  const numbers = child(n, sect, "w:pgNumType");
  put(out, "page numbers", attr(n, numbers, "w", "fmt"), "decimal");
  put(out, "page numbers from", attr(n, numbers, "w", "start"));
  for (const [name, el] of [["line numbers", "w:lnNumType"], ["page border", "w:pgBorders"]] as const) {
    const at = child(n, sect, el);
    if (at >= 0) put(out, `~${name}`, canonical(n, at), `<${el} ></>`);
  }
  put(out, "first page of its own", s.firstPage ? "on" : undefined);
  const settings = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "settings"));
  put(out, "even pages of their own", evenAndOddPages(settings) ? "on" : undefined);
  const mar = child(n, sect, "w:pgMar");
  const shows = (kind: string): boolean => wdoc.stories.some((x) => x.scope.startsWith(kind));
  for (const [name, value, shown] of [["header from the edge", "header", shows("hdr")], ["footer from the edge", "footer", shows("ftr")], ["gutter", "gutter", true]] as const)
    if (mar >= 0 && shown) put(out, name, `${points(Number(attr(n, mar, "w", value) ?? 0))} pt`, "0 pt");
  if (s.columns > 1) put(out, "between columns", `${points(Number(attr(n, child(n, sect, "w:cols"), "w", "space") ?? 720))} pt`);
  put(out, "text on the page", attr(n, child(n, sect, "w:vAlign"), "w", "val"), "top");
  return out;
}

const keys = new WeakMap<Look, string>();
/** One text for all looks with the same values. */
export function keyOf(look: Look): string {
  const had = keys.get(look);
  if (had !== undefined) return had;
  const made = [...look].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)).map(([k, v]) => `${k}=${v}`).join("\u0001");
  keys.set(look, made);
  return made;
}

/** What a value reads where its look has none. */
const USUAL: Readonly<Record<string, string>> = {
  bold: "not bold", italic: "not italic", underlined: "not underlined", struck: "not struck through", "double struck": "not double struck through",
  place: "on the line", hidden: "shown", colour: "auto", highlight: "none", alignment: "left", "line spacing": "1", shading: "none", border: "none",
  indent: "0 pt", "right indent": "0 pt", "first line": "0 pt", "space before": "0 pt", "space after": "0 pt", columns: "1", starts: "nextPage",
};
/** Values that read on their own, with no name before them. */
const PLAIN: ReadonlySet<string> = new Set(["bold", "italic", "underlined", "struck", "double struck", "place", "hidden", "size", "alignment", "alt text"]);

/** One value of a look that two files have differently, null where one has none. */
export interface Turn {
  readonly name: string;
  readonly was: string | null;
  readonly now: string | null;
}
/** Where a page head stands is a matter of the head: it is told of files that both have one. */
const OF_HEADS: ReadonlySet<string> = new Set(["header from the edge", "footer from the edge"]);

export function turnsOf(was: Look, now: Look): Turn[] {
  return [...new Set([...was.keys(), ...now.keys()])]
    .filter((k) => was.get(k) !== now.get(k) && (!OF_HEADS.has(k) || was.size === 0 || now.size === 0 || (was.has(k) && now.has(k))))
    .map((name) => ({ name, was: was.get(name) ?? null, now: now.get(name) ?? null }));
}

/** One side of the turns, in words: "12 pt · centered". */
export const sideSaid = (turns: readonly Turn[], side: "was" | "now"): string =>
  turns
    .filter((t) => !t.name.startsWith("~"))
    .map((t) => `${PLAIN.has(t.name) ? "" : `${t.name} `}${t[side] ?? usualOf(t)}`)
    .join(" · ");
const usualOf = ({ name, was, now }: Turn): string => USUAL[name] ?? (was === "on" || now === "on" ? "off" : "none");

/** The turns in words: "12 pt → 14 pt · changed: shading of words". */
export function turnsSaid(turns: readonly Turn[]): string {
  const told = turns.filter((t) => !t.name.startsWith("~"));
  const said = told.map((t) => `${PLAIN.has(t.name) ? "" : `${t.name} `}${t.was ?? usualOf(t)} → ${t.now ?? usualOf(t)}`);
  const names = turns.filter((t) => t.name.startsWith("~")).map((t) => t.name.slice(1));
  return [...new Set([...said, ...(names.length === 0 ? [] : [`changed: ${[...new Set(names)].join(", ")}`])])].join(" · ");
}
