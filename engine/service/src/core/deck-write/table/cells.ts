// A new table cell: its text in one paragraph, or in one a bare ¶ parts it into, as a cell's line shows them and
// doc.edit reads them, each a copy of the look of the deck's table cell it stands beside, the cell's own body and cell
// properties copied too, aligned right in a column of numbers, and at a size the call sends.
// Marked text shows its marks; a cell holds no markup or anchor. A composed table's cells sit in the middle of their
// row, and its emphasised column or row is filled and bold, its header cell dark with the badge in capitals above its
// text, all set in the cell's own properties and list style, not on runs.
import type { Mark, RefusalReason } from "@agentic-office/contracts";
import { breaksOf, PARAGRAPH_BREAK, writtenOf } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { markupOf } from "../markup.ts";
import { escapeText } from "../../xml/escape.ts";
import { areFigures } from "../../pieces/columns.ts";
import { facedAll, facesOn } from "../east-asian-face.ts";
import { newEl, PPR_ATTRS, RPR_ATTRS, withAttr } from "../el.ts";
import { linkedNew, PartLinks } from "../links.ts";
import { written } from "../marks.ts";
import { newParagraph } from "../newpara.ts";
import { paraText, writePara, type Para } from "../para.ts";
import type { Paint } from "../shapes/paint.ts";
import { fillXml } from "../shapes/xml.ts";
import type { DeckWork } from "../work.ts";
import type { CellLook } from "./look.ts";
import { spokenAs } from "../language-beside.ts";
import { spokenOn } from "../shapes/add.ts";

/** A year in a table's first column names its row. */
const YEAR = /^(1[89]|2[01])\d\d$/u;

/** A cell's words with the marks round them read, not printed: `**£28,250**` is a figure. */
const read = (cell: string): string => {
  const words = writtenOf(cell, "");
  return (words.ok ? words.value.text : cell).trim();
};

/**
 * Each column whose body cells all hold figures, empty cells aside, and at least one does; not a first column of
 * years, which name the rows as words do.
 */
export function numberColumns(rows: readonly (readonly string[])[], header: boolean): boolean[] {
  const body = rows.slice(header ? 1 : 0);
  return (rows[0] ?? []).map((_, c) => {
    const texts = body.map((r) => read(r[c] ?? "")).filter((x) => x !== "");
    if (c === 0 && (rows[0] ?? []).length > 1 && texts.every((t) => YEAR.test(t))) return false;
    return areFigures(texts);
  });
}

/** How a composed table marks a cell: emphasised, as its header (dark, with the badge) or in its body (tinted). */
export interface CellMark {
  readonly middle: boolean;
  readonly emphasis: "head" | "body" | null;
  readonly badge: string | null;
  readonly badgePt: number;
  /** The badge's ink: accent2 where it reads on the head's fill, else the ink that does (inkOn). */
  readonly badgeInk: Paint;
}

export interface CellSpec {
  readonly text: string;
  /** The slide part it is written in, whose relationships its links name. */
  readonly part: PartName;
  readonly look: CellLook | null;
  /** The marks the line of the cell whose look it copies leaves unprinted: its text with no mark keeps no other. */
  readonly given?: readonly Mark[] | null;
  readonly right: boolean;
  readonly sizePt: number | null;
  /** With no look to copy, its text in the middle of its row, which may be taller than the text. */
  readonly middle?: boolean;
  readonly mark?: CellMark;
  /** A figure with a column of words after it: 0.25 in between them, where no line parts the two. */
  readonly apart?: boolean;
}

/** The cell's a:tcPr with its right inset 0.25 in. */
const apartTcPr = (tcPr: string): string =>
  tcPr.replace(/\smarR="[^"]*"/u, "").replace(/^<[\w:]*tcPr/u, '$& marR="228600"');

const FILL = {
  head: (a: string): string => `<${a}solidFill><${a}schemeClr val="tx2"/></${a}solidFill>`,
  body: (a: string): string =>
    `<${a}solidFill><${a}schemeClr val="accent2"><${a}lumMod val="20000"/><${a}lumOff val="80000"/></${a}schemeClr></${a}solidFill>`,
} as const;
const CELL_FILLS =
  /<(\w+:)?(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)\b[\s\S]*?(<\/\1?\2>|\/>)/u;

/** The cell's a:tcPr with the mark's middle anchor and fill, the copied one's own fill dropped. */
function markedTcPr(a: string, tcPr: string | null, m: CellMark): string {
  const own = (tcPr ?? `<${a}tcPr/>`).replace(CELL_FILLS, "");
  const open = /^<[^>]*?(\/?)>/u.exec(own);
  if (open === null) return own;
  let head = open[0].replace(/\s?\/?>$/u, "").replace(/\sanchor="[^"]*"/u, "");
  if (m.middle) head += ' anchor="ctr"';
  const fill = m.emphasis === null ? "" : FILL[m.emphasis](a);
  const rest = open[1] === "/" ? `</${a}tcPr>` : own.slice(open[0].length);
  const at = rest.search(new RegExp(`<${a}(headers|extLst)\\b|</${a}tcPr>`, "u"));
  return `${head}>${rest.slice(0, at)}${fill}${rest.slice(at)}`;
}

/** The cell's list style: bold, light on the dark header, and a second level for the badge in small capitals. */
function markedLst(a: string, m: CellMark): string {
  if (m.emphasis === null) return `<${a}lstStyle/>`;
  const ink = (slot: string): string =>
    `<${a}solidFill><${a}schemeClr val="${slot}"/></${a}solidFill>`;
  const lvl1 = `<${a}lvl1pPr><${a}defRPr b="1">${m.emphasis === "head" ? ink("bg1") : ""}</${a}defRPr></${a}lvl1pPr>`;
  const sz = Math.round(m.badgePt * 100);
  const lvl2 = `<${a}lvl2pPr marL="0" indent="0"><${a}defRPr sz="${sz}" b="1" cap="all">${fillXml(a, m.badgeInk)}</${a}defRPr></${a}lvl2pPr>`;
  return `<${a}lstStyle>${lvl1}${m.badge === null ? "" : lvl2}</${a}lstStyle>`;
}

/** The badge's paragraph at the second level, its look from the cell's list style. */
const badgeXml = (a: string, badge: string): string =>
  `<${a}p><${a}pPr lvl="1"/><${a}r><${a}rPr lang="en-US"/><${a}t>${escapeText(badge)}</${a}t></${a}r></${a}p>`;

/** One paragraph of the cell, its words `text`, or the refusal they earn. */
function paragraphOf(
  w: DeckWork,
  a: string,
  s: CellSpec,
  text: string,
  index: number,
  path: string,
): Para | RefusalReason {
  const markup = markupOf(w.ctx, text, index, path, false);
  if (markup !== null) return markup;
  const nw = written(w, text, path, null);
  if (!nw.ok) return nw.reason;
  const like = s.look?.para ?? null;
  const p = newParagraph(
    w,
    a,
    nw.value.text,
    nw.value.marks,
    1,
    like === null ? { kind: "copy", para: null } : { kind: "like", para: like },
    s.given ?? null,
  );
  // A cell with no look to copy takes the theme's body faces from its style, or those the deck's slides show instead.
  const slide = like === null ? w.state.deck.slides.find((x) => x.part === s.part) : undefined;
  const worded = slide === undefined ? p.items : facedAll(p.items, facesOn(w.state.deck, slide), a);
  const pPr = s.right ? withAttr(p.pPr ?? newEl(`${a}pPr`), "algn", "r", PPR_ATTRS) : p.pPr;
  const sz = s.sizePt === null ? null : String(Math.round(s.sizePt * 100));
  const sized = (r: Para["items"][number]): Para["items"][number] =>
    r.kind === "run" && sz !== null
      ? { ...r, rPr: withAttr(r.rPr ?? newEl(`${a}rPr`), "sz", sz, RPR_ATTRS) }
      : r;
  // Every paragraph's end mark takes the size too, as PowerPoint writes a table set to one size.
  const end =
    sz === null ? p.end : withAttr(p.end ?? newEl(`${a}endParaRPr`), "sz", sz, RPR_ATTRS);
  const own = w.state.deck.slides.find((x) => x.part === s.part);
  const cell = spokenAs({ ...p, pPr, items: worded.map(sized), end }, own === undefined ? undefined : spokenOn(w, own));
  return linkedNew(() => new PartLinks(w, s.part), cell, nw.value.links ?? []);
}

/** One a:tc in the slide's DrawingML prefix `a` (with its colon), and the plain text a read shows of it. */
export function cellXml(
  w: DeckWork,
  a: string,
  s: CellSpec,
  index: number,
  path: string,
): { readonly xml: string; readonly text: string } | RefusalReason {
  const parts = breaksOf(s.text).split(PARAGRAPH_BREAK);
  const made = parts.map((x) => paragraphOf(w, a, s, parts.length === 1 ? x : x.trim(), index, path));
  const refused = made.find((x) => "code" in x);
  if (refused !== undefined) return refused;
  const paras = made.flatMap((x) => ("code" in x ? [] : [x]));
  const m = s.mark;
  const lst = m === undefined ? (s.look?.lstStyle ?? `<${a}lstStyle/>`) : markedLst(a, m);
  const badge = m?.badge == null ? "" : badgeXml(a, m.badge);
  const own =
    m === undefined
      ? (s.look?.tcPr ?? `<${a}tcPr${s.middle === true ? ' anchor="ctr"' : ""}/>`)
      : markedTcPr(a, s.look?.tcPr ?? null, m);
  const tcPr = s.apart === true ? apartTcPr(own) : own;
  return {
    xml:
      `<${a}tc><${a}txBody>${s.look?.bodyPr ?? `<${a}bodyPr/>`}${lst}` +
      `${badge}${paras.map(writePara).join("")}</${a}txBody>${tcPr}</${a}tc>`,
    text: paras.map(paraText).join(" "),
  };
}
