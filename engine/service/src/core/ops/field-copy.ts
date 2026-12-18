// A copy of a field its part already holds, written where new text names that field by its token, as a copy and
// paste in Word copies a field: its code and its last result, each run as the field has it. Only a field of plain runs
// in one paragraph is copied: one over paragraphs, with a pending change, a form field, or one whose runs hold more
// than text, as a picture or a note, has parts a second copy would break.
import { isEquation } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { present } from "../projection/present.ts";
import { LEFT_OUT, newEquation, type EquationSpot } from "./equation-copy.ts";
import { holdsPageFields, newPageField, pageFieldOf } from "./page-fields.ts";
import {
  allPieces,
  children,
  type Named,
  type Piece,
  type Story,
  type WDoc,
} from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

/** What a run of a copied field may hold. */
const RUN_PARTS: ReadonlySet<string> = new Set([
  "w:rPr",
  "w:t",
  "w:tab",
  "w:br",
  "w:cr",
  "w:fldChar",
  "w:instrText",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:lastRenderedPageBreak",
  "w:sym",
]);

type Field = Extract<Piece, { k: "field" }>;

/** A run a copy may repeat: its parts are text and field marks, and no marker holds a form field's data. */
const plainRun = (n: Named, r: number): boolean =>
  n.name[r] === "w:r" &&
  children(n, r).every((c) => {
    const name = n.name[c] ?? "";
    return RUN_PARTS.has(name) && (name !== "w:fldChar" || children(n, c).length === 0);
  });

/** The markup of a copy of field f, or null when it cannot be copied. */
function copyOf(n: Named, f: Field): string | null {
  if (f.revs.length > 0 || f.box !== undefined || f.end < 0) return null;
  const source = (el: number): string => {
    const r = elementRange(n.t, el);
    return n.t.source.slice(r.from, r.to);
  };
  if (f.construct === "field.simple")
    return children(n, f.at).every((c) => plainRun(n, c)) ? source(f.at) : null;
  const parent = n.t.parent[f.at] ?? -1;
  if (parent < 0 || n.t.parent[f.end] !== parent) return null;
  const span = children(n, parent).filter((c) => c >= f.at && c <= f.end);
  if (!span.every((c) => plainRun(n, c) || LEFT_OUT.has(n.name[c] ?? ""))) return null;
  return span.flatMap((c) => (LEFT_OUT.has(n.name[c] ?? "") ? [] : [source(c)])).join("");
}

/** Each token a field of the story shows, with the markup of a copy of the first such field that can be copied. */
export function fieldCopies(story: Story, wdoc: WDoc): ReadonlyMap<string, string> {
  const copies = new Map<string, string>();
  for (const p of allPieces(story.blocks)) {
    if (p.k !== "field") continue;
    const token = present([p], wdoc).text;
    if (copies.has(token)) continue;
    const xml = copyOf(story.named, p);
    if (xml !== null) copies.set(token, xml);
  }
  return copies;
}

/** A token's markup: a copy's, as it stands, or a new field's, whose runs are written as `write` writes words. */
export type FieldCopy = string | ((write: (words: string) => string) => string);

/**
 * The markup `tokens` make in the part: a copy of the field each ⟦field …⟧ names, a new page field in a header or
 * footer (page-fields.ts), a new equation for each ⟦equation …⟧ where `spot` writes it (equation-copy.ts); and the
 * tokens that make none.
 */
export function copiesOf(
  wdoc: WDoc,
  part: PartName,
  tokens: readonly string[] | undefined,
  spot: EquationSpot,
): { readonly copies: ReadonlyMap<string, FieldCopy>; readonly missing: readonly string[] } {
  if (tokens === undefined || tokens.length === 0) return { copies: new Map(), missing: [] };
  const story = wdoc.stories.find((s) => s.part === part);
  const all = story === undefined ? new Map<string, string>() : fieldCopies(story, wdoc);
  const paged = story !== undefined && holdsPageFields(story.scope);
  const copies = new Map<string, FieldCopy>();
  for (const t of tokens) {
    const page = paged ? pageFieldOf(t) : null;
    const xml =
      page !== null
        ? newPageField(page.name, page.result)
        : story !== undefined && isEquation(t)
          ? (newEquation(story, t, spot) ?? undefined)
          : all.get(t);
    if (xml !== undefined) copies.set(t, xml);
  }
  return { copies, missing: [...new Set(tokens)].filter((t) => !copies.has(t)) };
}

/** `text` written by `write`, each copy's token in it replaced by the copy's markup. */
export function withCopies(
  text: string,
  copies: ReadonlyMap<string, FieldCopy> | undefined,
  write: (words: string) => string,
): string {
  if (copies === undefined || copies.size === 0) return write(text);
  let out = "";
  let at = 0;
  for (const m of text.matchAll(/⟦[^⟦⟧]*⟧/gu)) {
    const copy = copies.get(m[0]);
    if (copy === undefined) continue;
    const xml = typeof copy === "string" ? copy : copy(write);
    const words = text.slice(at, m.index);
    out += `${words === "" ? "" : write(words)}${xml}`;
    at = m.index + m[0].length;
  }
  const rest = text.slice(at);
  return `${out}${rest === "" ? "" : write(rest)}`;
}
