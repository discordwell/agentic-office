// A drawing's parts written and told: each shape, line, text and group of it made and declared with its anchor, at the
// box the slide's text shows, in one group that carries the drawing's name and alt text. Names are the drawing's own,
// `id="oak"`, or those PowerPoint gives a shape of the kind.
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import type { AddDrawing } from "@agentic-office/types";
import type { Drawing, DrawnGroup, DrawnPart, DrawnShape, DrawnText, Place, Preset, WordLine } from "../../drawing/index.ts";
import { union } from "../../fit/index.ts";
import { slideBox } from "../../pml/transform.ts";
import type { SlideModel } from "../../pml/index.ts";
import { groupXml } from "../shapes/xml.ts";
import type { DeckWork, NewMember } from "../work.ts";
import { lineXml, shapeXml, textXml, type Brush, type Placed } from "./xml.ts";

interface Ctx {
  readonly w: DeckWork;
  readonly slide: SlideModel;
  readonly brush: Brush;
  readonly op: OpId;
}

/** A part as written: its markup, the box it takes up on the slide, how many shapes it is, and its anchors. */
interface Made {
  readonly xml: string;
  readonly box: Box;
  readonly shapes: number;
  readonly member: NewMember;
}

const nextId = (c: Ctx): number => c.w.shapeIds.next(c.slide.part, c.w.plan.tokens(c.slide.part));

const whole = (n: number): Emu => Math.round(n) as Emu;
function boxOf(b: Brush, p: Place): Box {
  return { x: whole(b.dx + b.k * p.x), y: whole(b.dy + b.k * p.y), w: whole(b.k * p.w), h: whole(b.k * p.h) };
}

const textOf = (l: WordLine): string => l.runs.map((r) => r.text).join("");

const PRESETS: Readonly<Record<Preset, readonly [string, string]>> = {
  rect: ["Rectangle", "rectangle"],
  ellipse: ["Oval", "oval"],
  triangle: ["Isosceles Triangle", "triangle"],
  diamond: ["Diamond", "diamond"],
  homePlate: ["Arrow: Pentagon", "pentagon arrow"],
  chevron: ["Arrow: Chevron", "chevron"],
  rightArrow: ["Arrow: Right", "right arrow"],
};

/** What PowerPoint calls a shape of the kind, and what the receipt does. */
function kindOf(s: DrawnShape): readonly [string, string] {
  if (s.geometry.kind === "path") return ["Freeform", "freeform"];
  if (s.geometry.kind === "arc") return ["Arc", "arc"];
  if (s.geometry.kind === "round") return ["Rounded Rectangle", "rounded rectangle"];
  if (s.geometry.kind === "preset") return PRESETS[s.geometry.prst];
  const headed = s.stroke !== null && (s.stroke.heads.start || s.stroke.heads.end);
  return headed ? ["Straight Arrow Connector", "arrow"] : ["Straight Connector", "line"];
}

/** A piece of the drawing and its paragraphs made and declared, as a save checks them against the file it wrote. */
function told(c: Ctx, box: Box, label: string, words: readonly WordLine[]): NewMember {
  const { w, op } = c;
  const slide = w.slideNumber(c.slide);
  const texts = words.map(textOf);
  const only = texts.length === 1 ? (texts[0] ?? "") : null;
  const anchor = w.mint(op);
  w.facts.made.push({ op, anchor, kind: "member", slide, label: only === null ? label : `${label} "${only}"`, from: null });
  w.declare({ op, anchor, kind: "member", text: only, box });
  const paragraphs = texts.length < 2 ? [] : texts.map((text): AnchorId => {
    const a = w.mint(op);
    w.facts.made.push({ op, anchor: a, kind: "paragraph", slide, label: text, from: null });
    w.declare({ op, anchor: a, kind: "paragraph", text, box: null });
    return a;
  });
  return { anchor, paragraphs };
}

function placedAt(c: Ctx, p: Place, name: string | null, kind: string): Placed {
  const id = nextId(c);
  return { id, name: name ?? `${kind} ${id - 1}`, box: boxOf(c.brush, p), turn: p.turn };
}

function shapeMade(c: Ctx, s: DrawnShape): Made {
  const [kind, label] = kindOf(s);
  const p = placedAt(c, s.at, s.name, kind);
  const box = slideBox({ box: p.box, rot: p.turn }, []);
  const member = told(c, box, label, s.words);
  if (s.geometry.kind === "line" && s.stroke !== null)
    return { xml: lineXml(c.brush, p, s.geometry.rising, s.stroke), box, shapes: 1, member };
  const geometry = s.geometry.kind === "line" ? ({ kind: "preset", prst: "rect" } as const) : s.geometry;
  const xml = shapeXml(c.brush, p, { geometry, fill: s.fill, stroke: s.stroke, words: s.words, wraps: s.words.length > 0 && !s.tight });
  return { xml, box, shapes: 1, member };
}

function textMade(c: Ctx, t: DrawnText): Made {
  const p = placedAt(c, t.at, t.name, "TextBox");
  const box = slideBox({ box: p.box, rot: p.turn }, []);
  return { xml: textXml(c.brush, p, t), box, shapes: 1, member: told(c, box, "text box", t.words) };
}

function made(c: Ctx, p: DrawnPart): Made {
  if (p.kind === "shape") return shapeMade(c, p);
  return p.kind === "text" ? textMade(c, p) : groupMade(c, p);
}

/** A group inside the drawing; its id is taken before its members', as the ids of a slide run in the order made. */
function groupMade(c: Ctx, g: DrawnGroup): Made {
  const id = nextId(c);
  const anchor = c.w.mint(c.op);
  const members = g.parts.map((p) => made(c, p));
  const box = around(members);
  const name = g.name ?? `Group ${id - 1}`;
  c.w.facts.made.push({ op: c.op, anchor, kind: "member", slide: c.w.slideNumber(c.slide), label: `group "${name}"`, from: null });
  c.w.declare({ op: c.op, anchor, kind: "member", text: null, box });
  return {
    xml: groupXml(c.brush.x, { id, name, box, members: members.map((m) => m.xml).join("") }),
    box,
    shapes: members.reduce((n, m) => n + m.shapes, 0),
    member: { anchor, paragraphs: [], members: members.map((m) => m.member) },
  };
}

const around = (ms: readonly Made[]): Box =>
  union(ms.map((m) => m.box)) ?? { x: whole(0), y: whole(0), w: whole(0), h: whole(0) };

/** The whole drawing as one group of the slide, in front of its other pieces. */
export function groupOf(c: Ctx, d: Drawing, op: AddDrawing): { readonly anchor: AnchorId; readonly box: Box; readonly shapes: number } {
  const id = nextId(c);
  const anchor = c.w.mint(c.op);
  const name = op.name ?? d.name ?? `Drawing ${id - 1}`;
  const label = `group "${name}"`;
  // Told before its shapes: the first piece a call made is the one its line stands for.
  c.w.facts.made.push({ op: c.op, anchor, kind: "piece", slide: c.w.slideNumber(c.slide), label, from: null });
  const members = d.parts.map((p) => made(c, p));
  const box = around(members);
  c.w.declare({ op: c.op, anchor, kind: "piece", text: null, box });
  c.w.facts.pieces.push({ op: c.op, anchor, before: null, after: box, what: label });
  c.w.pieces.push({
    op: c.op,
    slide: c.slide,
    xml: groupXml(c.brush.x, { id, name, box, ...(op.alt === "" ? {} : { descr: op.alt }), members: members.map((m) => m.xml).join("") }),
    anchor,
    paragraphs: [],
    id,
    members: members.map((m) => m.member),
  });
  return { anchor, box, shapes: members.reduce((n, m) => n + m.shapes, 0) };
}
