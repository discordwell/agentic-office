// A class's members: every paragraph with text gets a role from its piece. A title placeholder is title, a ctrTitle
// cover.title, a subTitle subtitle, a body or obj placeholder body at the paragraph's level, a free text box or shape
// text, a table's first row table.header and its other rows table.body, a notes body notes. Each member also carries
// the layout placeholder its piece matches, so a layout that declares its own look for the role and level gathers its
// members into a class of its own.
import type { TextRole } from "@agentic-office/contracts";
import {
  layoutOf,
  masterOf,
  matchPlaceholder,
  type DeckModel,
  type LayoutModel,
  type MasterModel,
  type ParagraphModel,
  type PieceModel,
  type PlaceholderModel,
  type SlideModel,
  type TextAt,
  type TextBody,
} from "../pml/index.ts";

export interface Member {
  /** From 0, in presentation order. */
  readonly slideIndex: number;
  readonly slide: SlideModel;
  readonly master: MasterModel;
  readonly layout: LayoutModel | null;
  readonly role: TextRole;
  /** 1 for every role but body. */
  readonly level: number;
  readonly at: TextAt;
  /** The piece's spTree path; [-1] for notes. */
  readonly path: readonly number[];
  readonly cell: readonly [number, number] | null;
  readonly paragraph: number;
  readonly para: ParagraphModel;
  readonly piece: PieceModel | null;
  /** The layout placeholder the piece matches, whose own look may make a class of its own. */
  readonly layoutPh: PlaceholderModel | null;
}

export function paragraphText(p: ParagraphModel): string {
  return p.runs.map((r) => (r.kind === "text" || r.kind === "field" ? r.text : "")).join("");
}

export const hasText = (p: ParagraphModel): boolean => paragraphText(p).trim() !== "";

export function roleOf(p: PieceModel): TextRole | null {
  const t = p.placeholder?.type;
  if (t === "title") return "title";
  if (t === "ctrTitle") return "cover.title";
  if (t === "subTitle") return "subtitle";
  if (t === "body" || t === "obj") return "body";
  return p.placeholder === null && (p.kind === "text" || p.kind === "shape") ? "text" : null;
}

interface Where {
  readonly slideIndex: number;
  readonly slide: SlideModel;
  readonly master: MasterModel;
  readonly layout: LayoutModel | null;
}

function bodyMembers(
  w: Where,
  body: TextBody,
  role: TextRole,
  at: TextAt,
  path: readonly number[],
  cell: readonly [number, number] | null,
  piece: PieceModel | null,
  layoutPh: PlaceholderModel | null,
): Member[] {
  return body.paragraphs.flatMap((para, paragraph) =>
    hasText(para)
      ? [
          {
            ...w,
            role,
            level: role === "body" ? para.level : 1,
            at,
            path,
            cell,
            paragraph,
            para,
            piece,
            layoutPh,
          },
        ]
      : [],
  );
}

function pieceMembers(w: Where, p: PieceModel, path: readonly number[]): Member[] {
  const out: Member[] = [];
  const role = roleOf(p);
  if (role !== null && p.text !== null) {
    const ph =
      p.placeholder === null ? null : matchPlaceholder(w.layout, w.master, p.placeholder).layout;
    out.push(...bodyMembers(w, p.text, role, { piece: path }, path, null, p, ph));
  }
  p.table?.rows.forEach((row, r) =>
    row.cells.forEach((cell, c) => {
      const tr: TextRole = r === 0 ? "table.header" : "table.body";
      const at: TextAt = { piece: path, cell: [r, c] };
      out.push(...bodyMembers(w, cell.text, tr, at, path, [r, c], p, null));
    }),
  );
  p.children.forEach((child, j) => out.push(...pieceMembers(w, child, [...path, j])));
  return out;
}

/** Every member of the deck, slide by slide in presentation order. */
export function membersOf(deck: DeckModel): Member[] {
  return deck.slides.flatMap((slide, slideIndex) => {
    const master = masterOf(deck, slide);
    if (master === null) return [];
    const w: Where = { slideIndex, slide, master, layout: layoutOf(deck, slide) };
    const notes = slide.notes?.body ?? null;
    return [
      ...slide.pieces.flatMap((p, i) => pieceMembers(w, p, [i])),
      ...(notes === null
        ? []
        : bodyMembers(w, notes, "notes", { notes: true }, [-1], null, null, null)),
    ];
  });
}
