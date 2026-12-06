// What the compare's tests share: two versions written by hand, opened with anchor maps of no common lineage unless a
// test makes one from the other, and a change list read back as short lines.
import type { ChangeList, CompareSide, DocState } from "@agentic-office/contracts";
import { mintInitialAnchors } from "../anchors/index.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { docx, p, r, type FixtureParts } from "../wml/docx.fixture.ts";
import { entropy } from "../wml/seeded.fixture.ts";
import { compareDocs } from "./compare.ts";

export const para = (text: string, rPr = ""): string => p(r(text, rPr));
export const body = (texts: readonly string[]): string => texts.map((t) => para(t)).join("");

/** A version opened with its own anchor map, drawn from `seed`. */
export function version(parts: FixtureParts | string, seed: number): DocState {
  const opened = openPackage(
    docx(typeof parts === "string" ? { body: parts } : parts),
    DEFAULT_LIMITS,
  );
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(seed)) };
}

/** Two versions of unrelated lineage: no anchor is in both maps. */
export function versions(
  before: FixtureParts | string,
  after: FixtureParts | string,
): { readonly a: DocState; readonly b: DocState } {
  return { a: version(before, 101), b: version(after, 202) };
}

export function listOf(a: CompareSide, b: CompareSide): ChangeList {
  const out = compareDocs(a, b);
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.refusal)}`);
  return out.list;
}

/** Each change as one line: `changed "x" → "y"`, `inserted "y"`, `deleted "x"`. */
export function lines(list: ChangeList): string[] {
  return list.changes.map((c) => {
    const before = c.before === null ? "" : JSON.stringify(c.before.text);
    const after = c.after === null ? "" : JSON.stringify(c.after.text);
    return c.before !== null && c.after !== null
      ? `${c.kind} ${before} → ${after}`
      : `${c.kind} ${before}${after}`;
  });
}
