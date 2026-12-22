// Hidden facts: what a person watching the deck would not see, printed in every header so text there cannot pass as
// instructions unseen. Hidden slides and pieces; text wholly off the slide; text drawn in its shape's own fill
// colour or under 4 pt; macros; and external targets other than hyperlinks, which a viewer sees as link text.
import type { HiddenDeckFact, KeptDeckPart, OpenDocument } from "@agentic-office/contracts";
import { packageParts, relationshipsOf, transitionalType } from "../opc/index.ts";
import { lastSegment } from "../sml/kept-kinds.ts";
import { onceForSlide } from "./by-slide.ts";
import { coverOf, drawColor } from "./color.ts";
import { effectiveRun, type TextAt } from "./inherit.ts";
import { IDENTITY_MAP } from "./masters.ts";
import { layoutOf, masterOf } from "./match.ts";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "./model.ts";

const hasWords = (b: TextBody | null): boolean =>
  b?.paragraphs.some((p) =>
    p.runs.some((r) => (r.kind === "text" || r.kind === "field") && r.text.trim() !== ""),
  ) ?? false;

function offSlide(deck: DeckModel, p: PieceModel): boolean {
  const b = p.box;
  return (
    p.boxFrom !== "none" &&
    (b.x + b.w <= 0 || b.x >= deck.size.cx || b.y + b.h <= 0 || b.y >= deck.size.cy)
  );
}

function fillRgb(deck: DeckModel, slide: SlideModel, p: PieceModel): string | null {
  const fill =
    typeof p.fill === "object" ? p.fill : p.fill === "inherited" ? (p.style?.fill ?? null) : null;
  const master = masterOf(deck, slide);
  // A fill that shows more of what is behind it than of itself hides no words of its own colour.
  if (fill === null || master === null || coverOf(fill) < 0.5) return null;
  const map = slide.clrMapOvr ?? layoutOf(deck, slide)?.clrMapOvr ?? master.clrMap ?? IDENTITY_MAP;
  return drawColor(fill, { theme: master.theme.colors, map }).rgb;
}

function invisible(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
): "same_as_fill" | "under_4pt" | null {
  const body = p.text;
  if (body === null || !hasWords(body)) return null;
  const fill = fillRgb(deck, slide, p);
  const at: TextAt = { piece: path };
  for (const [k, para] of body.paragraphs.entries())
    for (const [j, r] of para.runs.entries()) {
      if (r.kind !== "text" || r.text.trim() === "") continue;
      const look = effectiveRun(deck, slide, at, k, j);
      if (look.sizePt < 4) return "under_4pt";
      if (fill !== null && look.color.rgb === fill) return "same_as_fill";
    }
  return null;
}

function pieceFacts(
  deck: DeckModel,
  slide: SlideModel,
  pieces: readonly PieceModel[],
  path: readonly number[],
): HiddenDeckFact[] {
  return pieces.flatMap((p, i): HiddenDeckFact[] => {
    const at = [...path, i];
    if (p.hidden) return [{ kind: "hidden_piece", slide: slide.key, piece: at }];
    const out: HiddenDeckFact[] = [];
    if ((hasWords(p.text) || p.kind === "table") && offSlide(deck, p))
      out.push({ kind: "off_slide_text", slide: slide.key, piece: at });
    const why = invisible(deck, slide, p, at);
    if (why !== null) out.push({ kind: "invisible_text", slide: slide.key, piece: at, why });
    return [...out, ...pieceFacts(deck, slide, p.children, at)];
  });
}

function externalTargets(doc: OpenDocument): string[] {
  const out = new Set<string>();
  for (const s of [null, ...packageParts(doc).map((p) => p.name)])
    for (const r of relationshipsOf(doc, s))
      if (r.external && lastSegment(transitionalType(r.type)) !== "hyperlink") out.add(r.target);
  return [...out];
}

export function hiddenFacts(
  deck: DeckModel,
  doc: OpenDocument,
  kept: readonly KeptDeckPart[],
): HiddenDeckFact[] {
  const out: HiddenDeckFact[] = [];
  for (const s of deck.slides) {
    if (s.hidden) out.push({ kind: "hidden_slide", slide: s.key });
    out.push(...onceForSlide(deck, s, "hidden", () => pieceFacts(deck, s, s.pieces, [])));
  }
  for (const k of kept)
    if (k.kind === "vba" && /vbaProject\.bin$/iu.test(k.part))
      out.push({ kind: "macros", part: k.part });
  for (const target of externalTargets(doc)) out.push({ kind: "external_link", target });
  return out;
}
