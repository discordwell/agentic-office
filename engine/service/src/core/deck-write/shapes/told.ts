// What add_shapes tells the receipt and the effect guard: each new piece made and declared at its box, a group's
// members and a shape's paragraphs with their anchors, a receipt line per piece with its box (fit follows it), and
// one sentence for the call.
import type { AnchorId, Box, OpId } from "@agentic-office/types";
import type { SlideModel } from "../../pml/index.ts";
import type { DeckWork } from "../work.ts";
import type { SpSpec } from "./xml.ts";

export interface Item {
  readonly xml: string;
  readonly box: Box;
  /** "rounded rectangle", "text box", "arrow". */
  readonly label: string;
  readonly texts: readonly string[];
  readonly id: number;
  /** A shape's spec, from which line-up.ts writes it again; absent for a line or arrow. */
  readonly sp?: SpSpec;
}
export interface Told {
  readonly op: OpId;
  readonly slide: SlideModel;
  readonly items: readonly Item[];
  readonly group: { readonly id: number; readonly name: string; readonly box: Box } | null;
  /** The group's markup with its members; null when the items stand alone. */
  readonly xml: string | null;
  readonly where: string;
  readonly arrange: "row" | "column" | "grid" | "timeline" | null;
  /** What line-up.ts aligned, as a receipt line; null when nothing was. */
  readonly lined: string | null;
}

const plural = (n: number, one: string): string =>
  `${n} ${one}${n === 1 ? "" : one.endsWith("x") ? "es" : "s"}`;
const whatOf = (it: Item): string =>
  it.texts[0] === undefined || it.texts[0] === "" ? it.label : `${it.label} "${it.texts[0]}"`;

/** "3 rounded rectangles", "a timeline of 6 steps". */
function counted(t: Told): string {
  if (t.arrange === "timeline")
    return `a timeline of ${plural(t.items.filter((x) => x.label === "ellipse").length, "step")}`;
  const by = new Map<string, number>();
  for (const it of t.items) by.set(it.label, (by.get(it.label) ?? 0) + 1);
  return [...by].map(([label, n]) => plural(n, label)).join(", ");
}

/** One item made and declared, with its paragraphs' anchors when it holds several. */
function madeItem(
  w: DeckWork,
  t: Told,
  it: Item,
  kind: "piece" | "member",
): { readonly anchor: AnchorId; readonly paragraphs: AnchorId[] } {
  const slide = w.slideNumber(t.slide);
  const anchor = w.mint(t.op);
  const paragraphs = it.texts.length > 1 ? it.texts.map(() => w.mint(t.op)) : [];
  w.facts.made.push({ op: t.op, anchor, kind, slide, label: whatOf(it), from: null });
  w.declare({
    op: t.op,
    anchor,
    kind,
    text: it.texts.length === 1 ? (it.texts[0] ?? "") : null,
    box: it.box,
  });
  w.facts.pieces.push({ op: t.op, anchor, before: null, after: it.box, what: whatOf(it) });
  paragraphs.forEach((a, k) => {
    const text = it.texts[k] ?? "";
    w.facts.made.push({ op: t.op, anchor: a, kind: "paragraph", slide, label: text, from: null });
    w.declare({ op: t.op, anchor: a, kind: "paragraph", text, box: null });
  });
  return { anchor, paragraphs };
}

export function told(w: DeckWork, t: Told): void {
  const slide = w.slideNumber(t.slide);
  if (t.group === null || t.xml === null) {
    for (const it of t.items) {
      const m = madeItem(w, t, it, "piece");
      w.pieces.push({
        op: t.op,
        slide: t.slide,
        xml: it.xml,
        anchor: m.anchor,
        paragraphs: m.paragraphs,
        id: it.id,
      });
    }
  } else {
    const anchor = w.mint(t.op);
    const label = `group "${t.group.name}"`;
    w.facts.made.push({ op: t.op, anchor, kind: "piece", slide, label, from: null });
    w.declare({ op: t.op, anchor, kind: "piece", text: null, box: t.group.box });
    w.facts.pieces.push({
      op: t.op,
      anchor,
      before: null,
      after: t.group.box,
      what: t.arrange === "timeline" ? `${label}, ${counted(t)}` : `${label} of ${counted(t)}`,
    });
    const members = t.items.map((it) => madeItem(w, t, it, "member"));
    w.pieces.push({
      op: t.op,
      slide: t.slide,
      xml: t.xml,
      anchor,
      paragraphs: [],
      id: t.group.id,
      members,
    });
  }
  const grouped = t.group === null ? "" : `, grouped as "${t.group.name}"`;
  const laid = t.arrange === null ? "" : t.arrange === "timeline" ? "" : `, as a ${t.arrange}`;
  w.facts.said.push(`${counted(t)} added on slide ${slide} ${t.where}${laid}${grouped}`);
  if (t.lined !== null) w.facts.said.push(t.lined);
}
