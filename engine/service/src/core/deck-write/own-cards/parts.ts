// One part of the deck's own card written again: its markup as the deck drew it, at a new box, with new words in the look
// of its own. What it leads to, its id, its name and its alt text are the old card's and do not come.
import type { ColorValue } from "@agentic-office/contracts";
import type { Box, MarkSpan, ShapeWords } from "@agentic-office/types";
import { near, wordsIn } from "../../forms/seen.ts";
import type { PieceModel } from "../../pml/index.ts";
import { escapeText } from "../../xml/escape.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { bulletXml } from "../shapes/xml.ts";

/** A piece that draws, no group: its markup, where it stands on the slide, and whether it holds words. */
export interface Leaf {
  readonly xml: string;
  readonly box: Box;
  readonly words: boolean;
  /** What it says in the old deck, for what it is for (slots.ts); "" for a part with no words. */
  readonly said: string;
  /** It draws a box: a fill, or a line around it. */
  readonly filled: boolean;
  readonly fill: PieceModel["fill"];
  readonly picture: boolean;
  /** A circle, which stays one in a card of another width. */
  readonly round: boolean;
  readonly sizePt: number;
  readonly bold: boolean;
  /** The colour its first words set; null where they set none. */
  readonly ink: ColorValue | null;
  readonly label: string;
  readonly name: string;
}

const STAYS = /<(a:hlinkClick|a:hlinkHover|a:stCxn|a:endCxn|p:custDataLst|p:extLst|a:extLst)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/\1>)/gu;
const NAMES: Readonly<Record<string, readonly [string, string]>> = {
  rect: ["rectangle", "Rectangle"],
  roundRect: ["rounded rectangle", "Rounded Rectangle"],
  ellipse: ["ellipse", "Oval"],
  chevron: ["chevron", "Chevron"],
};

/** The size and weight a piece's words show, and the colour they set. */
export type TypeOf = (p: PieceModel) => Pick<Leaf, "sizePt" | "bold" | "ink">;

/** The pieces a card is made of, its groups opened. */
export function leavesOf(t: XmlTokens, p: PieceModel, typeOf: TypeOf): Leaf[] {
  if (p.kind === "group") return p.children.flatMap((c) => leavesOf(t, c, typeOf));
  const xml = t.source.slice(p.src.from, p.src.to).replace(STAYS, "");
  const said = wordsIn(p);
  const words = said !== "";
  const filled = (p.fill !== "none" && p.fill !== "inherited") || p.outline;
  const [label, name] = p.kind === "connector" ? ["line", "Straight Connector"] : words && !filled ? ["text box", "TextBox"] : (NAMES[p.geometry ?? ""] ?? ["shape", "Shape"]);
  const type = words ? typeOf(p) : { sizePt: 0, bold: false, ink: null };
  return [{ xml, box: p.box, words, said, filled, fill: p.fill, picture: p.picture !== null, round: p.geometry === "ellipse" && near(p.box.w, p.box.h, 0.05), ...type, label, name }];
}

const MARKS: Readonly<Record<string, string>> = { b: ' b="1"', i: ' i="1"', u: ' u="sng"', s: ' strike="sngStrike"' };

function marked(rPr: string, marks: readonly MarkSpan["marks"][number][]): string {
  return marks.reduce((out, m) => {
    const attr = MARKS[m];
    const name = attr?.trim().split("=")[0] ?? "";
    return attr === undefined ? out : out.replace(new RegExp(`\\s${name}="[^"]*"`, "u"), "").replace(/^<a:rPr\b/u, `<a:rPr${attr}`);
  }, rPr);
}

function runsOf(words: ShapeWords, rPr: string): string {
  const cuts = [...(words.marks ?? [])];
  const out: string[] = [];
  const write = (text: string, marks: MarkSpan["marks"]): void => {
    const look = marked(rPr, marks);
    text.split("↵").forEach((x, i) => {
      if (i > 0) out.push(`<a:br>${look}</a:br>`);
      if (x !== "") out.push(`<a:r>${look}<a:t>${escapeText(x)}</a:t></a:r>`);
    });
  };
  let at = 0;
  for (const c of cuts) {
    write(words.text.slice(at, c.from), []);
    write(words.text.slice(c.from, c.to), c.marks);
    at = c.to;
  }
  write(words.text.slice(at), []);
  return out.join("");
}

const scaled = (xml: string, by: number): string =>
  by === 1 ? xml : xml.replace(/\ssz="(\d+)"/gu, (_, n: string) => ` sz="${Math.round((Number(n) * by) / 50) * 50}"`);

interface ParaLook {
  readonly pPr: string;
  readonly rPr: string;
}

/** The look of each paragraph of the body that has words, its run's that says the most. */
function looksIn(body: string): ParaLook[] {
  return [...body.matchAll(/<a:p>([\s\S]*?)<\/a:p>/gu)].flatMap(([, p = ""]) => {
    const runs = [...p.matchAll(/<a:r>([\s\S]*?)<a:t[^>]*>([\s\S]*?)<\/a:t><\/a:r>/gu)].filter((r) => (r[2] ?? "").trim() !== "");
    if (runs.length === 0) return [];
    const most = [...runs].sort((a, b) => (b[2] ?? "").length - (a[2] ?? "").length)[0];
    const pPr = /^\s*(<a:pPr\b(?:[^>]*\/>|[\s\S]*?<\/a:pPr>))/u.exec(p)?.[1] ?? "";
    return [{ pPr, rPr: /<a:rPr\b(?:[^>]*\/>|[\s\S]*?<\/a:rPr>)/u.exec(most?.[1] ?? "")?.[0] ?? '<a:rPr lang="en-US"/>' }];
  });
}

const DRAWS = /<a:bu(?:Char|AutoNum|Blip)\b/u;
/** The a:pPr of a point of a list: the deck's own where it draws a bullet, else that with one, the words hanging from it. */
function pointed(pPr: string, rPr: string): string {
  if (DRAWS.test(pPr)) return pPr;
  const size = Number(/\ssz="(\d+)"/u.exec(rPr)?.[1] ?? "1800") / 100;
  const { attrs, mark } = bulletXml("a:", size);
  const [, had = "", kids = ""] = /^<a:pPr\b([^>]*?)(?:\/>|>([\s\S]*)<\/a:pPr>)$/u.exec(pPr) ?? [];
  const kept = kids.replace(/<a:bu[A-Z]\w*\b(?:[^>]*\/>|[\s\S]*?<\/a:bu\w+>)/gu, "");
  const at = kept.search(/<a:(?:tabLst|defRPr|extLst)\b/u);
  const [before, after] = at < 0 ? [kept, ""] : [kept.slice(0, at), kept.slice(at)];
  return `<a:pPr${had.replace(/\s(?:marL|indent)="[^"]*"/gu, "")}${attrs}>${before}${mark}${after}</a:pPr>`;
}

export interface PartAsked {
  readonly id: number;
  readonly box: Box;
  /** Null for a part with no words. */
  readonly words: readonly ShapeWords[] | null;
  readonly lang: string;
  /** What its text's sizes are multiplied by. */
  readonly scale: number;
  /** An outline in place of its own (a:ln). */
  readonly line?: string;
}

/** The shape with `line` for its outline, where the schema has it: after its fill, before its effects. */
const outlined = (xml: string, line: string): string =>
  xml.replace(/(<p:spPr\b[^>]*>)([\s\S]*?)(<\/p:spPr>)/u, (_, open: string, look: string, close: string) => {
    const rest = look.replace(/<a:ln\b(?:[^>]*\/>|[\s\S]*?<\/a:ln>)/u, "");
    const at = rest.search(/<a:(?:effectLst|effectDag|scene3d|sp3d)\b/u);
    return `${open}${at < 0 ? rest + line : rest.slice(0, at) + line + rest.slice(at)}${close}`;
  });

const BODY = /(<p:txBody>)([\s\S]*?)(<\/p:txBody>)/u;

/** The part's markup at its new box, with its new words. */
export function partXml(leaf: Leaf, x: PartAsked): string {
  const b = x.box;
  const at = `<a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.w}" cy="${b.h}"/>`;
  const placed = (x.line === undefined ? leaf.xml : outlined(leaf.xml, x.line))
    .replace(/<p:cNvPr\b[^>]*?(\/?)>/u, (_, end: string) => `<p:cNvPr id="${x.id}" name="${leaf.name} ${x.id - 1}"${end}>`)
    .replace(/<a:off\b[^>]*\/>\s*<a:ext\b[^>]*\/>/u, at);
  const { words } = x;
  if (words === null) return placed.replace(BODY, (_, open: string, body: string, close: string) => `${open}${body.replace(/<a:p>[\s\S]*<\/a:p>/u, `<a:p><a:endParaRPr lang="${x.lang}"/></a:p>`)}${close}`);
  return placed.replace(BODY, (_, open: string, body: string, close: string) => {
    const looks = looksIn(body);
    const paragraphs = words.map((w, i) => {
      const look = looks[Math.min(i, looks.length - 1)] ?? { pPr: "", rPr: "<a:rPr/>" };
      const rPr = scaled(look.rPr, x.scale).replace(/\s(?:lang|altLang|err|dirty)="[^"]*"/gu, "").replace(/^<a:rPr\b/u, `<a:rPr lang="${x.lang}"`);
      return `<a:p>${w.bullet === true ? pointed(look.pPr, rPr) : look.pPr}${runsOf(w, rPr)}</a:p>`;
    });
    const head = body.slice(0, body.indexOf("<a:p>")).replace(/<a:normAutofit\b[^>]*\/>/u, "<a:normAutofit/>");
    return `${open}${head}${paragraphs.join("")}${close}`;
  });
}
