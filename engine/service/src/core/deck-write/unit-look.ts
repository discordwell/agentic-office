// What the effect guard holds a declared unit to besides its words: its look as the class compares it (core/pieces'
// memberLook), and the spans whose colour is not the paragraph's, which a span format writes and no line mark prints.
// Both are read from the draft as written and again from the bytes saved.
import type { ClassLook } from "@agentic-office/contracts";
import { memberLook } from "../pieces/looks.ts";
import type { DeckState } from "../pieces/state.ts";
import { fieldAtom } from "../pieces/text.ts";
import { effectiveRun, type ParagraphModel, type RunModel } from "../pml/index.ts";
import { unitLine } from "./lines.ts";
import type { BodyLoc, Unit } from "./units.ts";

/** The paragraph a unit is or stands for: a paragraph, or a piece or cell that holds one. */
export function paragraphOf(
  u: Unit,
): { readonly loc: BodyLoc; readonly p: number; readonly para: ParagraphModel } | null {
  const at =
    u.kind === "paragraph"
      ? { loc: u.body, p: u.paragraph }
      : (u.kind === "piece" || u.kind === "member" || u.kind === "cell") &&
          u.body?.body.paragraphs.length === 1
        ? { loc: u.body, p: 0 }
        : null;
  if (at === null) return null;
  const para = at.loc.body.paragraphs[at.p];
  return para === undefined ? null : { ...at, para };
}

/** A run's length in the paragraph's plain text (pieces/text.ts plainText). */
export function runLength(r: RunModel): number {
  if (r.kind === "text") return r.text.length;
  if (r.kind === "field") return fieldAtom(r.type).length;
  return r.kind === "break" ? 1 : "⟦math⟧".length;
}

/** The unit's look as the class compares it, the face with its theme reference; null for a unit that is no paragraph. */
export function unitLook(state: DeckState, u: Unit): ClassLook | null {
  const at = paragraphOf(u);
  if (at === null) return null;
  const { loc, p, para } = at;
  const { face: name, ...rest } = memberLook(state.deck, loc.slide, loc.at, p, para);
  const run = para.runs.findIndex(
    (r, i) =>
      (r.kind === "text" || r.kind === "field") &&
      r.text.length > 0 &&
      effectiveRun(state.deck, loc.slide, loc.at, p, i).face.toLowerCase() === name?.toLowerCase(),
  );
  const face = run < 0 ? undefined : effectiveRun(state.deck, loc.slide, loc.at, p, run);
  return face === undefined ? rest : { ...rest, face: { ref: face.fontRef, name: face.face } };
}

/** A look as the class compares it: a face by its name, a colour by its reference, else its hex. */
export function lookKey(l: ClassLook | null): string {
  if (l === null) return "none";
  const color = l.color === undefined ? null : (l.color.ref ?? l.color.rgb.toUpperCase());
  return JSON.stringify([
    l.face?.name.toLowerCase() ?? null,
    l.sizePt ?? null,
    l.bold ?? null,
    l.italic ?? null,
    color,
    l.align ?? null,
    l.bullet ?? null,
  ]);
}

/** The text runs whose drawn colour is not the one most characters show, as "from-to colour", joined where they meet. */
function colourSpans(state: DeckState, loc: BodyLoc, p: number, para: ParagraphModel): string[] {
  const runs: { from: number; to: number; key: string }[] = [];
  let at = 0;
  para.runs.forEach((r, i) => {
    const n = runLength(r);
    if (r.kind === "text" && n > 0) {
      const c = effectiveRun(state.deck, loc.slide, loc.at, p, i).color;
      runs.push({ from: at, to: at + n, key: c.ref ?? c.rgb.toUpperCase() });
    }
    at += n;
  });
  const weight = new Map<string, number>();
  for (const r of runs) weight.set(r.key, (weight.get(r.key) ?? 0) + r.to - r.from);
  const main = [...weight].sort((a, b) => b[1] - a[1])[0]?.[0];
  const out: { from: number; to: number; key: string }[] = [];
  for (const r of runs) {
    if (r.key === main) continue;
    const last = out.at(-1);
    if (last?.key === r.key && last.to === r.from) last.to = r.to;
    else out.push({ ...r });
  }
  return out.map((s) => `${s.from}-${s.to} ${s.key}`);
}

/** A declared unit's line: as the projection prints it, then each span whose colour is not the paragraph's. */
export function declaredLine(state: DeckState, u: Unit): string | null {
  const line = unitLine(state, u, true);
  const at = paragraphOf(u);
  const spans = at === null ? [] : colourSpans(state, at.loc, at.p, at.para);
  return line === null || spans.length === 0 ? line : `${line}|colour ${spans.join(", ")}`;
}
