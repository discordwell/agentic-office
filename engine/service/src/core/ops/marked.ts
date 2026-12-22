// New text's marks: the spans the agent marked, cut to the pieces a write puts in new runs, each with the marks the
// line shows plus the style's ones it leaves unprinted, and the run format that turns the properties a piece copies
// into exactly those marks. A word the diff keeps must keep the marks the agent gives it: changing the marks of words
// that stay is doc.format's, and new text with no marks takes what it replaces.
import type { InlineToken, Mark, RefusalReason } from "@agentic-office/contracts";
import { MARK_ORDER } from "@agentic-office/contracts/marks";
import type { MarkSpan, TypedSpan } from "@agentic-office/types";
import type { RunFormat } from "../revisions/write/format.ts";
import type { RunProps } from "../styles/index.ts";
import type { Fit } from "./added-fit.ts";
import type { Kept, NewRun } from "./diff.ts";

const union = (a: readonly Mark[], b: readonly Mark[]): Mark[] =>
  MARK_ORDER.filter((m) => a.includes(m) || b.includes(m));

/** Offsets at..at+text.length of a new text as its pieces, or undefined when no span marks any of it. */
export function runsOf(
  text: string,
  at: number,
  spans: readonly TypedSpan[] | undefined,
  drop: readonly Mark[],
): NewRun[] | undefined {
  const inside = (spans ?? []).filter((s) => s.to > at && s.from < at + text.length);
  if (inside.length === 0) return undefined;
  const out: NewRun[] = [];
  let pos = 0;
  for (const s of inside) {
    const from = Math.max(0, s.from - at);
    const to = Math.min(text.length, s.to - at);
    if (from > pos) out.push({ text: text.slice(pos, from), marks: null });
    const side = s.side === undefined ? {} : { side: s.side };
    out.push({ text: text.slice(from, to), marks: union(s.marks, drop), ...side });
    pos = to;
  }
  if (pos < text.length) out.push({ text: text.slice(pos), marks: null });
  return out;
}

/** The words of a span that names its side are the new ones, so none of them is a word kept (added-fit.ts). */
export const sidesFit = (spans: readonly TypedSpan[]): Fit => ({
  unlike: (_, { at }) => spans.some((s) => s.side !== undefined && s.from <= at && at < s.to),
  apart: () => false,
});

const script = (v: RunProps["vert"]): "superscript" | "subscript" | "baseline" =>
  v === "sup" ? "superscript" : v === "sub" ? "subscript" : "baseline";

/** What to set on a copy of a run whose effective properties are `have`, so that it shows exactly `want`. */
export function formatFor(want: readonly Mark[], have: RunProps): RunFormat {
  const on = (m: Mark): boolean => want.includes(m);
  const vert = on("sup") ? "sup" : on("sub") ? "sub" : undefined;
  return {
    ...(on("b") === (have.b === true) ? {} : { bold: on("b") }),
    ...(on("i") === (have.i === true) ? {} : { italic: on("i") }),
    ...(on("u") === (have.u === true) ? {} : { underline: on("u") }),
    ...(on("s") === (have.s === true || have.dstrike === true) ? {} : { strike: on("s") }),
    ...(script(vert) === script(have.vert) ? {} : { script: script(vert) }),
  };
}

/** Each unit of a block's match text with the marks it shows, null for an atom, a tab or a line break. */
function unitMarks(tokens: readonly InlineToken[]): (readonly Mark[] | null)[] {
  return tokens.flatMap((t) => {
    if (t.t === "link") return unitMarks(t.children);
    if (t.t === "text") return Array.from({ length: t.text.length }, () => t.marks);
    return Array.from({ length: t.t === "atom" ? t.token.length : 1 }, () => null);
  });
}

const sameMarks = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length && a.every((m) => b.includes(m));

/** The marks a span gives offset `at` of new text, or null when no span marks it. */
const spanAt = (spans: readonly MarkSpan[], at: number): readonly Mark[] | null =>
  spans.find((s) => s.from <= at && at < s.to)?.marks ?? null;

/**
 * The refusal for a word the diff keeps whose marks the agent changed: each marked unit of it against the marks the
 * document shows there, less those the line drops. A word whose length folding changed is judged by its first unit.
 */
export function keptMarksProblem(
  kept: readonly Kept[],
  spans: readonly MarkSpan[] | undefined,
  inline: readonly InlineToken[],
  drop: readonly Mark[],
  path: string,
): RefusalReason | null {
  if (spans === undefined || spans.length === 0) return null;
  const units = unitMarks(inline);
  for (const k of kept) {
    if (k.givenText.trim() === "" || k.givenText.startsWith("⟦")) continue;
    const n = k.givenText.length === k.docText.length ? k.givenText.length : 1;
    for (let c = 0; c < n; c++) {
      const given = spanAt(spans, k.given + c);
      const shown = units[k.doc + c] ?? null;
      if (given === null || shown === null) continue;
      if (
        sameMarks(
          given,
          shown.filter((m) => !drop.includes(m)),
        )
      )
        continue;
      return {
        code: "invalid_input",
        issues: [
          {
            path,
            problem: `"${k.givenText}" stays as it is, and the marks it is given differ from the document's`,
            expected:
              "the marks the line shows on the words you keep: doc.format changes the marks of words that stay",
            didYouMean: null,
          },
        ],
      };
    }
  }
  return null;
}
