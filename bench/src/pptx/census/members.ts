// The census's class members: every paragraph with text gets a role from its piece, a title placeholder `title`, a
// ctrTitle `cover.title`, a subTitle `subtitle`, a body or obj placeholder `body` at its level, a free text box or
// shape `text`, a table's first row `table.header` and its other rows `table.body`, a notes body `notes`. Each member
// carries its effective and declared looks, from the bench's resolver.
import type { TextRole } from "@agentic-office/contracts";
import type { DeckRead, ParagraphRead, PieceRead, SlideRead } from "../reader/index.ts";
import {
  declaredRun,
  effectivePara,
  effectiveRun,
  layoutOf,
  type TextAt,
} from "../inherit/index.ts";
import { walkPieces } from "./keys.ts";
import { paragraphText } from "./units.ts";

export type Prop = "face" | "sizePt" | "bold" | "italic" | "color" | "align" | "bullet";
export const PROPS: readonly Prop[] = [
  "face",
  "sizePt",
  "bold",
  "italic",
  "color",
  "align",
  "bullet",
];
export type Value = string | number | boolean;

export interface Member {
  readonly slide: number;
  readonly master: string | null;
  readonly layout: string | null;
  readonly role: TextRole;
  readonly level: number;
  /** Each property's value as drawn: a run property by the value most of the paragraph's characters show. */
  readonly look: Readonly<Partial<Record<Prop, Value>>>;
  readonly declared: Readonly<Partial<Record<Prop, Value>>>;
  readonly at: TextAt;
  readonly piece: PieceRead;
}

function roleOf(piece: PieceRead): TextRole | null {
  const t = piece.placeholder?.type;
  if (t === "title") return "title";
  if (t === "ctrTitle") return "cover.title";
  if (t === "subTitle") return "subtitle";
  if (t === "body" || t === "obj") return "body";
  if (t === undefined && (piece.kind === "text" || piece.kind === "shape")) return "text";
  return null;
}

const bulletLabel = (b: {
  readonly kind: string;
  readonly char?: string;
  readonly scheme?: string;
}): string =>
  b.kind === "char"
    ? `char ${b.char ?? ""}`
    : b.kind === "auto"
      ? `auto ${b.scheme ?? ""}`
      : b.kind;

export function majority<T>(weighted: readonly (readonly [T, number])[]): T | undefined {
  const totals = new Map<string, { v: T; n: number }>();
  for (const [v, n] of weighted) {
    const k = JSON.stringify(v);
    const hit = totals.get(k) ?? { v, n: 0 };
    hit.n += n;
    totals.set(k, hit);
  }
  return [...totals.values()].sort((a, b) => b.n - a.n)[0]?.v;
}

function lookOfParagraph(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  i: number,
  p: ParagraphRead,
): Partial<Record<Prop, Value>> {
  const runs = p.runs.flatMap((r, ri) => {
    if (r.kind === "math" || r.kind === "break") return [];
    const look = effectiveRun(deck, slide, at, i, ri);
    return look === null ? [] : [{ look, n: r.text.length }];
  });
  const out: Partial<Record<Prop, Value>> = {};
  const pick = (prop: Prop, f: (l: (typeof runs)[number]["look"]) => Value | null): void => {
    const v = majority(
      runs.flatMap((r) => {
        const x = f(r.look);
        return x === null ? [] : [[x, r.n] as const];
      }),
    );
    if (v !== undefined) out[prop] = v;
  };
  pick("face", (l) => (l.notComputed.includes("face") ? null : l.face));
  pick("sizePt", (l) => l.sizePt);
  pick("bold", (l) => (l.notComputed.includes("bold") ? null : l.bold));
  pick("italic", (l) => (l.notComputed.includes("italic") ? null : l.italic));
  pick("color", (l) => (l.notComputed.includes("color") ? null : (l.color.ref ?? l.color.rgb)));
  const para = effectivePara(deck, slide, at, i);
  if (para !== null) {
    out.align = para.align;
    out.bullet = bulletLabel(para.bullet);
  }
  return out;
}

function declaredOf(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  i: number,
): Partial<Record<Prop, Value>> {
  const d = declaredRun(deck, slide, at, i);
  if (d === null) return {};
  return {
    face: d.face,
    sizePt: d.sizePt,
    bold: d.bold,
    italic: d.italic,
    color: d.color.ref ?? d.color.rgb,
  };
}

function membersOfSlide(deck: DeckRead, slide: SlideRead, s: number): Member[] {
  const base = { slide: s, master: slide.master, layout: layoutOf(deck, slide)?.name ?? null };
  const out: Member[] = [];
  const add = (
    role: TextRole,
    at: TextAt,
    piece: PieceRead,
    paragraphs: readonly ParagraphRead[],
  ): void =>
    paragraphs.forEach((p, i) => {
      if (paragraphText(p).trim() === "") return;
      out.push({
        ...base,
        role,
        level: role === "body" ? p.level : 1,
        look: lookOfParagraph(deck, slide, at, i, p),
        declared: declaredOf(deck, slide, at, i),
        at,
        piece,
      });
    });
  for (const { path, piece } of walkPieces(slide.pieces)) {
    const role = roleOf(piece);
    if (role !== null && piece.text !== null)
      add(role, { piece: path }, piece, piece.text.paragraphs);
    piece.table?.rows.forEach((row, r) =>
      row.cells.forEach((cell, c) =>
        add(
          r === 0 ? "table.header" : "table.body",
          { piece: path, cell: [r, c] },
          piece,
          cell.text?.paragraphs ?? [],
        ),
      ),
    );
  }
  const notes = slide.notes?.pieces.find((p) => p.placeholder?.type === "body");
  if (notes?.text !== null && notes !== undefined)
    add("notes", { notes: true }, notes, notes.text.paragraphs);
  return out;
}

export function membersOf(deck: DeckRead): Member[] {
  return deck.slides.flatMap((slide, s) => membersOfSlide(deck, slide, s));
}
