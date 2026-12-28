// The number typed at the start of a new heading's words where the document's own headings of its level have theirs from
// a list: "# Appendix B Hygiene" beside ⟨Appendix A⟩, "## Schedule 2 Fees", "# Part IV". It is read as that number, as
// "# ⟨Appendix B⟩ Hygiene" is, never as words the page would then show twice. The heading copies the nearest heading of
// its level numbered so (like.ts), and the save says the number the document gives it where that is another. A bare
// figure or letter is words ("# 10 Downing Street") unless it is the number that comes next.
import type { InlineToken } from "@agentic-office/contracts";
import { followsOn, headingTagged } from "./lists.ts";
import type { BlockLine } from "./line.ts";
import { formOf, partsOf, unended } from "./number-form.ts";
import { leadOf } from "./outline.ts";
import type { Entry, Seq } from "./seq.ts";

/** The new headings read so: each line with its number as its label, by "file:line". */
export type Headed = Map<string, BlockLine>;

/** The text of a list's number on a heading of the document, null for a line that is none. */
function numberOn(e: Entry | undefined, level: number): string | null {
  const b = e?.base?.block;
  if (b?.kind !== "heading" || b.headingLevel !== level || b.inCell !== null) return null;
  return /[\p{L}\p{N}]/u.test(b.list?.label ?? "") ? (b.list?.label ?? null) : null;
}

/** The number typed at a text's start in the form of `label`, and the words after it; `dash`: its headings' words start with one. */
function typedAs(
  text: readonly InlineToken[],
  label: string,
  dash: boolean,
): { readonly typed: string; readonly rest: InlineToken[] } | null {
  const [first, ...more] = text;
  if (first?.t !== "text" || first.signs === true) return null;
  const m = new RegExp(`^ *(${formOf(label)}[.:)]?)(?=[ \\u00a0]|$)`, "u").exec(first.text);
  if (m === null) return null;
  const left = first.text.slice(m[0].length);
  if (left === "" && more[0]?.t !== "tab" && more[0]?.t !== "text" && more.length > 0) return null;
  const trimmed = (s: string): string =>
    s.replace(dash ? /^[ \u00a0]+/u : /^[ \u00a0]*(?:[:\u2013\u2014-](?=[ \u00a0]))?[ \u00a0]*/u, "");
  if (left !== "") return { typed: m[1] ?? "", rest: [{ ...first, text: trimmed(left) }, ...more] };
  const [next, ...others] = more;
  if (next?.t === "text")
    return next.text.startsWith(" ")
      ? { typed: m[1] ?? "", rest: [{ ...next, text: trimmed(next.text) }, ...others] }
      : null;
  return { typed: m[1] ?? "", rest: next?.t === "tab" ? others : more };
}

const levelOf = (e: Entry | undefined): number | null =>
  e?.line.kind === "block" && e.line.marker?.m === "heading" ? e.line.marker.level : null;

/** Words of one letter, which start a heading's words as often as they number it. */
const WORDS: ReadonlySet<string> = new Set(["A", "a", "I", "i"]);

/** Whether a figure or letters alone, "5" or "C", are the number the heading at `k` gets: the next of its level, or the first. */
function goesOn(seq: Seq, k: number, level: number, typed: string): boolean {
  if (WORDS.has(typed)) return false;
  for (let j = k - 1; j >= 0; j--) {
    const e = seq.entries[j];
    const at = levelOf(e);
    if (at === null || at > level) continue;
    if (at < level) return typed === "1";
    const label = numberOn(e, level) ?? (e?.line.kind === "block" ? e.line.label : null);
    return label !== null && followsOn(`${unended(label)}.`, `${typed}.`);
  }
  return typed === "1";
}

/** Whether a number is a figure alone, or figures joined by dots: a clause number an outline may take (outline.ts). */
const figures = (label: string): boolean => /^[0-9.]+[:)]?$/u.test(label);

/** The prefixes the new lines number clauses of two parts or more by, "B" for "- B1.1 …": an outline takes those. */
const clausePrefixes = (seq: Seq): ReadonlySet<string> =>
  new Set(
    seq.entries.flatMap((e) => {
      const lead = e.base === null && e.line.kind === "block" ? leadOf(e.line.text) : null;
      return lead !== null && lead.clause.parts.length > 1 ? [lead.clause.prefix] : [];
    }),
  );

/** Line `k` with the number its words start with as its label, in the form of a heading's of the document, the nearest. */
function read(
  seq: Seq,
  k: number,
  e: Entry,
  only: "words" | "figures",
  taken: ReadonlySet<string>,
): BlockLine | null {
  const { line } = e;
  const level = levelOf(e);
  if (line.kind !== "block" || level === null || line.label !== null || headingTagged(line)) return null;
  if (e.base !== null || e.from !== undefined || e.refused || e.outline !== undefined) return null;
  const clause = leadOf(line.text)?.clause;
  if (only === "words" && clause !== undefined && taken.has(clause.prefix)) return null;
  const near = seq.entries
    .flatMap((x, j) => {
      const label = numberOn(x, level);
      return label === null || figures(label) !== (only === "figures") ? [] : [{ x, j, label }];
    })
    .sort((a, b) => Math.abs(a.j - k) - Math.abs(b.j - k));
  for (const { x, label } of near) {
    const words = x.base?.block.kind === "heading" ? x.base.block.text : "";
    const t = typedAs(line.text, label, /^[:\u2013\u2014-] /u.test(words));
    if (t === null) continue;
    if (partsOf(label).length === 1 && !goesOn(seq, k, level, unended(t.typed))) return null;
    return { ...line, label: t.typed, text: t.rest };
  }
  return null;
}

/**
 * Each new heading of the body whose words start with a number of its headings' form, read as one typed in ⟨ ⟩: before
 * the outlines (outline.ts) those with a word or a letter that no clause goes on from, after them the figures no
 * outline took.
 */
export function readHeadingNumbers(seq: Seq, only: "words" | "figures", headed: Headed): void {
  if (seq.group !== "body" || seq.entries.every((e) => e.base !== null)) return;
  const taken = clausePrefixes(seq);
  for (const [k, e] of seq.entries.entries()) {
    const line = read(seq, k, e, only, taken);
    if (line === null) continue;
    e.line = { ...line, anchor: e.line.anchor } as Entry["line"];
    headed.set(`${line.at.file}:${line.at.line}`, line);
  }
}
