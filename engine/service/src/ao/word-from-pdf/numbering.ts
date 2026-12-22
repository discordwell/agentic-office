// The lists of a finished Word file, written as Word keeps them: a definition a list, each level its sign or number,
// where it starts and where its words hang, and each item's paragraph numbered by it. The folder's lines hold an item
// as a paragraph that starts with a mark of private-use characters, the item's list and level, which is taken off here;
// and words that only look like a typed number or dash ("14. Mai", "1.1 Purpose") start with a guard, so the save keeps
// them as the words they are, which is taken off too.
import { escapeAttribute } from "../../core/xml/index.ts";
import { AFTER_NUMBERING, inProperties, placed } from "./markup.ts";
import type { LevelMark, ListLevel, WordList } from "./types.ts";

const [OPEN, CLOSE, GUARD] = ["\ue000", "\ue001", "\ue002"];

/** The mark an item's body.md line starts with. */
export const itemMark = (list: number, level: number, gap: number | null): string =>
  `${OPEN}${list}.${level}.${gap === null ? "" : Math.round(gap * 20)}${CLOSE}`;

/** Words that a save of body.md would read as an item's marker, or in a line also as a clause's number. */
const MARKER = /^\s*(?:[-–—*•·o]|\(?[a-zA-Z]{1,6}[.)]|\(?\d+[.)])\s+\S/u;
const CLAUSE = /^\s*(?:[A-Za-z]+\.? ?)?\d+(?:\.\d+)*[.)]?\s+\S/u;

/** What a line, or a cell's words, start with so that a save keeps them as they are: "" where it does so anyway. */
export const guard = (text: string, cell = false): string => (MARKER.test(text) || (!cell && CLAUSE.test(text)) ? GUARD : "");

/** The words of an empty paragraph's line, which the save would else take for none. */
export const EMPTY: string = GUARD;

/** The text without a guard, as a part of the file holds it. */
export const unguarded = (xml: string): string => xml.replaceAll(GUARD, "");

/** A list in points from where its text starts, as numbering.xml takes it. */
export interface PlacedList {
  readonly levels: WordList;
  /** Where the text it stands in starts, from the page's left edge. */
  readonly left: number;
}

/** A length as a person sets it, in twips: a multiple of an eighth of an inch or of 5 mm that is near, else to the half point. */
function twips(pt: number): number {
  for (const step of [9, 14.17]) {
    const k = Math.round(pt / step);
    if (k > 0 && Math.abs(k * step - pt) <= 0.9) return Math.round(k * step * 20);
  }
  return Math.max(0, Math.round(pt * 2) * 10);
}

/** The signs Word draws from a font of its own, by that font and its code there. */
const SIGN_FONT: Readonly<Record<string, readonly [font: string, code: string]>> = {
  "•": ["Symbol", "\uf0b7"],
  "◦": ["Courier New", "o"],
  o: ["Courier New", "o"],
  "▪": ["Wingdings", "\uf0a7"],
  "➢": ["Wingdings", "\uf0d8"],
  "✓": ["Wingdings", "\uf0fc"],
  "❖": ["Wingdings", "\uf076"],
};

/** What a level under a list's last one holds, for a person who sets an item further in. */
function deeper(from: LevelMark, by: number): LevelMark {
  if (from.k === "bullet") return { k: "bullet", sign: ["•", "◦", "▪"][by % 3] ?? "•" };
  const styles = ["decimal", "lowerLetter", "lowerRoman"] as const;
  const at = styles.findIndex((s) => s === from.style);
  return { ...from, style: styles[(at + by) % 3] ?? "decimal", start: 1 };
}

const at = (left: number, hanging: number): string => `<w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr>`;

/** One level's w:lvl: its number or sign, and where it and its words stand. */
function levelXml(k: number, mark: LevelMark, l: ListLevel | null, left: number, indent: number): string {
  const [format, start, text] =
    mark.k === "bullet"
      ? ["bullet", 1, SIGN_FONT[mark.sign]?.[1] ?? mark.sign]
      : [mark.style, mark.start, `${mark.before}%${k + 1}${mark.after}`];
  const font = mark.k === "bullet" ? SIGN_FONT[mark.sign]?.[0] : undefined;
  const flush = l !== null && l.flush !== null;
  const place =
    l === null
      ? at(indent, 360)
      : l.loose
        ? at(twips(l.x0 - left), 0)
        : at(twips(l.at - left), Math.min(twips(l.at - left), twips(l.at - (l.flush ?? l.x0))));
  return (
    `<w:lvl w:ilvl="${k}"><w:start w:val="${start}"/><w:numFmt w:val="${format}"/>` +
    `${l?.loose === true ? '<w:suff w:val="space"/>' : ""}<w:lvlText w:val="${escapeAttribute(text, '"')}"/><w:lvlJc w:val="${flush ? "right" : "left"}"/>${place}` +
    `${font === undefined ? "" : `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:hint="default"/></w:rPr>`}</w:lvl>`
  );
}

/** A list's definition, all nine levels: its own as the PDF sets them, the others going on from the nearest above. */
function definition(id: number, list: PlacedList): string {
  const own = [...list.levels.keys()].sort((a, b) => a - b);
  let indent = 0;
  const levels = Array.from({ length: 9 }, (_, k) => {
    const l = list.levels.get(k) ?? null;
    if (l !== null) {
      indent = twips(l.at - list.left);
      return levelXml(k, l.mark, l, list.left, indent);
    }
    const from = own.findLast((o) => o < k) ?? own[0] ?? 0;
    const mark = list.levels.get(from)?.mark ?? { k: "bullet" as const, sign: "•" };
    indent += 360;
    return levelXml(k, k < from ? { k: "bullet", sign: "•" } : deeper(mark, k - from), null, 0, indent);
  });
  const nsid = (0x4a000000 + id).toString(16).toUpperCase();
  return `<w:abstractNum w:abstractNumId="${id}"><w:nsid w:val="${nsid}"/><w:multiLevelType w:val="multilevel"/>${levels.join("")}</w:abstractNum>`;
}

const idsIn = (xml: string, name: string): number[] =>
  [...xml.matchAll(new RegExp(`<w:${name} w:${name}Id="(\\d+)"`, "gu"))].map((m) => Number(m[1]));

/** numbering.xml with the lists after its own, and the number each list goes by. */
export function withLists(xml: string, lists: readonly PlacedList[]): { readonly xml: string; readonly ids: readonly number[] } {
  if (lists.length === 0) return { xml, ids: [] };
  const abstract = Math.max(-1, ...idsIn(xml, "abstractNum")) + 1;
  const num = Math.max(0, ...idsIn(xml, "num")) + 1;
  const definitions = lists.map((l, k) => definition(abstract + k, l)).join("");
  const nums = lists.map((_, k) => `<w:num w:numId="${num + k}"><w:abstractNumId w:val="${abstract + k}"/></w:num>`).join("");
  const with_ = placed(xml, definitions, /<w:num |<\/w:numbering>/u);
  return { xml: placed(with_, nums, /<w:numIdMacAtCleanup|<\/w:numbering>/u), ids: lists.map((_, k) => num + k) };
}

const MARKED = new RegExp(`${OPEN}(\\d+)\\.(\\d+)\\.(\\d*)${CLOSE}`, "u");

/** A story's paragraphs with each item's mark made its numbering, in the style of its kind. */
export function numbered(xml: string, lists: readonly PlacedList[], ids: readonly number[]): string {
  return xml.replace(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu, (p) => {
    const m = MARKED.exec(p);
    if (m === null) return p;
    const [mark, list = "", level = "", gap = ""] = m;
    const bullet = lists[Number(list)]?.levels.get(Number(level))?.mark.k === "bullet";
    const style = `<w:pStyle w:val="${bullet ? "ListBullet" : "ListNumber"}"/>`;
    const num = `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${ids[Number(list)] ?? 0}"/></w:numPr>`;
    const space = gap === "" ? "" : `<w:spacing w:after="${gap}"/><w:contextualSpacing w:val="0"/>`;
    return inProperties(p.replace(mark, ""), (own) => {
      const said = placed(`${style}${own}`, num, AFTER_NUMBERING);
      return space === "" ? said : placed(said, space, /<w:(?:mirrorIndents|suppressOverlap|jc|textDirection|textAlignment|textboxTightWrap|outlineLvl|divId|cnfStyle|rPr|sectPr|pPrChange)\b/u);
    });
  });
}
