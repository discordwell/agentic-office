// The words of a SmartArt diagram: its points, in the order and at the levels its tree has them, and where the drawing
// that PowerPoint keeps beside them shows each. A point is presented by others (presOf), whose ids the drawing's shapes
// have; a shape that presents several shows their paragraphs one after another.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, relationshipsOf } from "../opc/index.ts";
import type { PieceModel } from "../pml/index.ts";
import { A, attr, descendants, DIAGRAM, int, kid, kids, nsAttr, R } from "../pml/xml.ts";
import { paraText, readPara } from "../deck-write/para.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const DRAWING = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

/** Where a diagram's data name the drawing of it, by its id among the relationships of the slide. */
export const DRAWN: RegExp = /(<(?:\w+:)?dataModelExt\b[^>]*\brelId=")([^"]*)"/u;

export interface DiagramPoint {
  /** Its modelId in the diagram's data. */
  readonly id: string;
  /** From 1, as deep as it stands in the diagram's tree. */
  readonly level: number;
  /** A line for each of its paragraphs, a line break within one a ↵; "" for a shape nobody has written in. */
  readonly text: string;
}

export interface Part {
  readonly part: PartName;
  readonly t: XmlTokens;
}
export interface Diagram {
  readonly data: Part;
  /** Null where the file has none, or one with no shapes: a viewer then draws the diagram from its data. */
  readonly drawing: Part | null;
}

const readIn = (doc: OpenDocument, part: PartName | null | undefined): Part | null => {
  const read = part == null ? undefined : partXml(doc, part);
  return part == null || read?.ok !== true ? null : { part, t: read.xml.tokens };
};

/** The parts of the diagram a piece holds; null for a piece that holds none, or one whose data does not read. */
export function diagramOf(doc: OpenDocument, p: PieceModel): Diagram | null {
  if (p.kind !== "smartart") return null;
  const slide = readIn(doc, p.src.part);
  const names = slide === null ? undefined : descendants(slide.t, p.src.token, "relIds", DIAGRAM)[0];
  if (slide === null || names === undefined) return null;
  const rels = relationshipsOf(doc, slide.part);
  const id = nsAttr(slide.t, names, R, "dm");
  const data = readIn(doc, rels.find((r) => r.id === id)?.part);
  if (data === null) return null;
  const ext = descendants(data.t, data.t.root, "dataModelExt", DSP)[0];
  const to = ext === undefined ? undefined : attr(data.t, ext, "relId");
  const drawn = readIn(doc, rels.find((r) => r.type === DRAWING && r.id === to)?.part);
  return { data, drawing: drawn === null || descendants(drawn.t, drawn.t.root, "sp", DSP).length === 0 ? null : drawn };
}

/** The paragraphs of a point or of a shape, by their tokens. */
export const parasIn = (t: XmlTokens, body: number | undefined): number[] => (body === undefined ? [] : kids(t, body, "p", A));
export const bodyOf = (t: XmlTokens, point: number): number | undefined => kid(t, point, "t", DIAGRAM);
export const saidIn = (t: XmlTokens, p: number): string => paraText(readPara(t, p));

/** What the drawing of a diagram shows, a line for each paragraph. */
export function drawnLines(doc: OpenDocument, p: PieceModel): string[] {
  const t = diagramOf(doc, p)?.drawing?.t;
  return t === undefined ? [] : descendants(t, t.root, "p", A).map((x) => saidIn(t, x));
}

/** Every point somebody writes in, by its id. */
export const pointsOf = (t: XmlTokens): ReadonlyMap<string, number> =>
  new Map(descendants(t, t.root, "pt", DIAGRAM).flatMap((el) => (["node", "asst"].includes(attr(t, el, "type") ?? "node") ? [[attr(t, el, "modelId") ?? "", el] as const] : [])));

interface Link {
  readonly from: string;
  readonly to: string;
  readonly at: number;
}
/** The links of one kind: a tree's from a point to those under it, a presentation's from a point to what shows it. */
export const linksOf = (t: XmlTokens, type: "parOf" | "presOf"): Link[] =>
  descendants(t, t.root, "cxn", DIAGRAM).flatMap((el) =>
    (attr(t, el, "type") ?? "parOf") === type ? [{ from: attr(t, el, "srcId") ?? "", to: attr(t, el, "destId") ?? "", at: int(attr(t, el, type === "parOf" ? "srcOrd" : "destOrd")) ?? 0 }] : [],
  );

/** The points of a diagram, each under the one it belongs to. */
export function diagramPoints(doc: OpenDocument, p: PieceModel): DiagramPoint[] {
  const d = diagramOf(doc, p);
  if (d === null) return [];
  const { t } = d.data;
  const points = pointsOf(t);
  const under = Map.groupBy(linksOf(t, "parOf"), (l) => l.from);
  const seen = new Set<string>();
  const walk = (id: string, level: number): DiagramPoint[] =>
    (under.get(id) ?? []).toSorted((a, b) => a.at - b.at).flatMap(({ to }) => {
      const el = points.get(to);
      if (el === undefined || seen.has(to)) return [];
      seen.add(to);
      return [{ id: to, level, text: parasIn(t, bodyOf(t, el)).map((x) => saidIn(t, x)).join("\n") }, ...walk(to, level + 1)];
    });
  const root = descendants(t, t.root, "pt", DIAGRAM).find((el) => attr(t, el, "type") === "doc");
  return root === undefined ? [] : walk(attr(t, root, "modelId") ?? "", 1);
}

export interface Shown {
  /** A shape's body in the drawing. */
  readonly body: number;
  /** Where the point's paragraphs begin among the shape's. */
  readonly from: number;
}

/** Where the drawing shows a point; null where a shape that presents it shows other words than its data. */
export function shownAt({ data: { t }, drawing }: Diagram, id: string): Shown[] | null {
  if (drawing === null) return [];
  const [points, links] = [pointsOf(t), linksOf(t, "presOf")];
  const linesOf = (point: string): string[] => {
    const el = points.get(point);
    return el === undefined ? [] : parasIn(t, bodyOf(t, el)).map((x) => saidIn(t, x));
  };
  const own = linesOf(id);
  const out: Shown[] = [];
  for (const shape of descendants(drawing.t, drawing.t.root, "sp", DSP)) {
    const name = attr(drawing.t, shape, "modelId");
    const body = kid(drawing.t, shape, "txBody", DSP);
    const its = links.filter((l) => l.to === name).toSorted((a, b) => a.at - b.at);
    const k = its.findIndex((l) => l.from === id);
    if (k < 0 || body === undefined) continue;
    const from = its.slice(0, k).reduce((n, l) => n + linesOf(l.from).length, 0);
    const shown = parasIn(drawing.t, body).slice(from, from + own.length).map((x) => saidIn(drawing.t, x));
    if (shown.join("\n") !== own.join("\n")) return null;
    out.push({ body, from });
  }
  // A drawing with words that no point has is of another program's making, and shows none that are written here.
  if (own.every((x) => x.trim() === "")) {
    const known = new Set([...points.keys()].flatMap(linesOf));
    if (descendants(drawing.t, drawing.t.root, "p", A).some((x) => saidIn(drawing.t, x).trim() !== "" && !known.has(saidIn(drawing.t, x)))) return null;
  }
  // Words that a shape of another name shows would be changed in the data alone.
  const [first = ""] = own.filter((x) => x.trim() !== "");
  const isShown = (): boolean => descendants(drawing.t, drawing.t.root, "p", A).some((x) => saidIn(drawing.t, x) === first);
  return out.length === 0 && first !== "" && isShown() ? null : out;
}
