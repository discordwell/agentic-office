// What a line looks like where its text does not say it: the XML of its box, its paragraph or its row with the words, the
// place and what no viewer sees taken out, and the picture's bytes or the chart's own drawing.
import { digest } from "@agentic-office/crypto/keyless";
import type { FiledLayout } from "@agentic-office/deck/laid-out";
import { partBytes, partXml } from "@agentic-office/service/core";
import type { Laid } from "./lines.ts";

/** What no viewer sees: a proofing mark, the language of a run, the ids an editor counts. */
const UNSEEN = / (?:dirty|err|lang|altLang|smtClean|noProof|bmk|id|name|descr|title)="[^"]*"/gu;
const EXT = /<(?:\w+:)?extLst\b[\s\S]*?<\/(?:\w+:)?extLst>/gu;
const BODY = /<((?:\w+:)?txBody)\b[\s\S]*?<\/\1>/u;
const PLACE = /<(?:\w+:)?(?:off|ext|chOff|chExt) [^>]*\/>/gu;
const PARA = /<((?:\w+:)?p)(?: [^>]*)?(?:\/>|>[\s\S]*?<\/\1>)/gu;
const ROW = /<((?:\w+:)?tr)\b[\s\S]*?<\/\1>/gu;
const CELL = /<((?:\w+:)?tc)\b[\s\S]*?<\/\1>/gu;
const RUN = /<((?:\w+:)?(?:r|fld|br))\b(?:[^>]*\/>|[^>]*>([\s\S]*?)<\/\1>)/gu;
const PROPS = /<((?:\w+:)?rPr)\b(?:[^>]*\/>|[\s\S]*?<\/\1>)/u;
const EMPTY = /<((?:\w+:)?rPr)\s*\/>|<((?:\w+:)?rPr)\s*><\/\2>/gu;

const seen = (xml: string): string => xml.replace(EXT, "").replace(UNSEEN, "").replace(EMPTY, "");

/** A paragraph's own settings and each stretch of its words of one look, by how long it is. */
function paragraphLook(xml: string): string {
  const own = seen(/<((?:\w+:)?pPr)\b(?:[^>]*\/>|[\s\S]*?<\/\1>)/u.exec(xml)?.[0] ?? "");
  const runs: [string, number][] = [];
  for (const [whole, , inner = ""] of xml.matchAll(RUN)) {
    const look = seen(PROPS.exec(inner)?.[0] ?? "");
    const n = /<(?:\w+:)?t>([\s\S]*?)<\/(?:\w+:)?t>/u.exec(whole)?.[1]?.length ?? 1;
    const last = runs.at(-1);
    if (last !== undefined && last[0] === look) last[1] += n;
    else if (n > 0) runs.push([look, n]);
  }
  return JSON.stringify([own, runs]);
}

export interface Looks {
  /** Of a row without its cells. */
  readonly of: (l: Laid) => string;
  /** Of each cell of a row. */
  readonly cells: (row: Laid) => readonly string[];
}

/** The look of each line of a deck, worked out when it is asked for. */
export function looksOf({ filed: { doc, pieces } }: FiledLayout, lines: readonly Laid[]): Looks {
  const shapes = new Map<string, string>();
  const partText = (part: string): string => {
    const read = partXml(doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const xmlOf = (box: string): string => {
    const had = shapes.get(box);
    if (had !== undefined) return had;
    const src = pieces.get(box)?.src;
    const xml = src === undefined ? "" : partText(src.part).slice(src.from, src.to);
    shapes.set(box, xml);
    return xml;
  };
  /** Each line's place among those of its kind under its box. */
  const nth = new Map<Laid, number>();
  const counts = new Map<string, number>();
  for (const l of lines) {
    const key = `${l.under ?? ""} ${l.kind}`;
    const k = counts.get(key) ?? 0;
    counts.set(key, k + 1);
    nth.set(l, k);
  }
  const parasOf = (xml: string): string[] => [...(BODY.exec(xml)?.[0] ?? "").matchAll(PARA)].map((m) => m[0]);
  const rowXml = (l: Laid): string => [...xmlOf(l.under ?? "").matchAll(ROW)][nth.get(l) ?? 0]?.[0] ?? "";
  const cells = (l: Laid): string[] => [...rowXml(l).matchAll(CELL)].map((m) => seen(m[0]).replace(PARA, (p) => paragraphLook(p)));
  const of = (l: Laid): string => {
    if (l.part === "notes" || l.kind === "slide" || l.kind === "alt" || l.kind === "chart") return "";
    if (l.kind === "paragraph") return paragraphLook(parasOf(xmlOf(l.under ?? ""))[nth.get(l) ?? 0] ?? "");
    if (l.kind === "row") return seen(rowXml(l).replace(CELL, ""));
    const model = pieces.get(l.line);
    const xml = xmlOf(l.line);
    const media = model?.picture?.media ?? null;
    const held = media === null ? undefined : partBytes(doc, media);
    const image = held?.ok === true ? digest("sha256", held.bytes) : "";
    const chart = l.chart === undefined ? "" : partText(model?.kept?.parts[0] ?? "").replace(/<((?:\w+:)?(?:cat|val|xVal|yVal|tx))>[\s\S]*?<\/\1>/gu, "");
    const members = model?.kind === "group" ? xml.replace(/(<(?:\w+:)?grpSpPr\b[\s\S]*?<\/(?:\w+:)?grpSpPr>|<(?:\w+:)?grpSpPr\s*\/>)[\s\S]*$/u, "$1") : xml;
    const paras = parasOf(members);
    const own = paras.length === 1 && model?.table == null ? paragraphLook(paras[0] ?? "") : "";
    // A table's widths stand on its line.
    const bare = seen(members.replace(ROW, "").replace(/<((?:\w+:)?tblGrid)>[\s\S]*?<\/\1>/u, "").replace(BODY, (b) => b.replace(PARA, ""))).replace(PLACE, "").replace(/ r:(?:embed|id|link|pict)="[^"]*"/gu, "");
    return JSON.stringify([bare, own, image, seen(chart)]);
  };
  return { of, cells };
}
