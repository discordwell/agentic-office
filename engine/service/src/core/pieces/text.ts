// A paragraph's words as the view prints them ("Marks matter"): the line notation of contracts/src/marks, so a bold
// or linked word reads as **bold** or [words](link) the way a Word line does. A mark prints only where it differs
// from what the piece's class or placeholder already gives every word. Fields are atoms, never their cached text; a
// break is ↵ and an equation ⟦math⟧.
import type { InlineToken, Mark, OpenDocument } from "@agentic-office/contracts";
import { dropOf, markedText } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import {
  effectiveRun,
  type DeckModel,
  type ParagraphModel,
  type PieceModel,
  type RunModel,
  type RunProps,
  type SlideModel,
  type TextAt,
} from "../pml/index.ts";

/** A field as an atom: "⟦slide number⟧", "⟦date⟧", or "⟦field TYPE⟧". */
export function fieldAtom(type: string): string {
  if (type === "slidenum") return "⟦slide number⟧";
  if (type.startsWith("datetime")) return "⟦date⟧";
  return `⟦field ${type}⟧`;
}

/** The text a reader sees, an atom for each field: what doc.edit's expect and doc.search match. */
export function plainText(p: ParagraphModel): string {
  return p.runs
    .map((r) =>
      r.kind === "text"
        ? r.text
        : r.kind === "field"
          ? fieldAtom(r.type)
          : r.kind === "break"
            ? "↵"
            : "⟦math⟧",
    )
    .join("");
}

function runMarks(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: number,
  i: number,
  r: Extract<RunModel, { kind: "text" }>,
): Mark[] {
  const look = effectiveRun(deck, slide, at, p, i);
  const out: Mark[] = [];
  if (look.bold) out.push("b");
  if (look.italic) out.push("i");
  if (r.props.underline !== undefined && r.props.underline !== "none") out.push("u");
  if (r.props.strike !== undefined && r.props.strike !== "noStrike") out.push("s");
  if ((r.props.baseline ?? 0) > 0) out.push("sup");
  if ((r.props.baseline ?? 0) < 0) out.push("sub");
  return out;
}

/** Where a link of `part` goes: its relationship's target, or the action a slide jump names. */
export function linkTarget(
  doc: OpenDocument,
  part: PartName,
  link: RunProps["link"],
): string | null {
  if (link === undefined) return null;
  const rel =
    link.rel === null ? undefined : relationshipsOf(doc, part).find((x) => x.id === link.rel);
  if (rel?.external === true) return rel.target;
  if (link.action?.includes("hlinksldjump") === true) return rel?.target ?? "slide";
  return rel?.target ?? link.action ?? null;
}

/** Where a click on a piece leads; null for a film's or a sound's, which plays it. */
export function pieceLink(doc: OpenDocument, part: PartName, p: PieceModel): string | null {
  return p.link?.action === "ppaction://media" ? null : linkTarget(doc, part, p.link);
}

/** The paragraph's tokens, each run with every mark it shows. */
export function paragraphTokens(
  doc: OpenDocument,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: number,
  para: ParagraphModel,
): InlineToken[] {
  const out: InlineToken[] = [];
  const part = "notes" in at ? (slide.notes?.part ?? slide.part) : slide.part;
  para.runs.forEach((r, i) => {
    let token: InlineToken;
    if (r.kind === "text")
      token = { t: "text", text: r.text, marks: runMarks(deck, slide, at, p, i, r) };
    else if (r.kind === "break") token = { t: "line_break" };
    else if (r.kind === "field") token = { t: "atom", atom: "field", token: fieldAtom(r.type) };
    else token = { t: "atom", atom: "symbol", token: "⟦math⟧" };
    const target = linkTarget(doc, part, "props" in r ? r.props.link : undefined);
    const last = out.at(-1);
    if (target === null) out.push(token);
    else if (last?.t === "link" && last.target === target)
      out[out.length - 1] = { ...last, children: [...last.children, token] };
    else out.push({ t: "link", target, children: [token] });
  });
  return out;
}

/** The paragraph in the line notation, the marks `given` leaves unprinted where every word carries them. */
export function markedLine(tokens: readonly InlineToken[], given: readonly Mark[]): string {
  return markedText(tokens, dropOf(tokens, given));
}
