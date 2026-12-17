// A line reads back as it was written: every character inside a span the line marks carries the mark after the save,
// the spaces and punctuation beside a word the save keeps included, in a direct save and in a tracked one, whose
// text changes stay the fewest words. The folder and an open of a copy of the saved file read it back alike.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { parseInline } from "@agentic-office/contracts/marks";
import { runAo } from "./cli.ts";
import { bodyFiles, copied, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
type Pair = readonly [base: string, written: string];

/**
 * Lines written over a document's lines, each keeping a word or more inside a marked span: at its start, in its
 * middle and at its end, two in a row, a span that ends in punctuation, a mark inside another, and each other mark.
 */
const CASES: readonly Pair[] = [
  ["Sales rose sharply which worried staff.", "**Send word soon which plan suits you.** Thanks."],
  ["Which room is free now?", "**Which door opens first** later."],
  ["Our van stays outside.", "**Please park near the van** tomorrow."],
  ["Keep the north gate shut.", "**Mind that north gate today** please."],
  ["Rates went up, sadly, last spring.", "**Prices rose again, sadly,** for now."],
  ["Fold each cloth twice before storing.", "**Fold *each cloth* twice** later."],
  ["Water the plants which are dry.", "*Mist every fern which wilts* today."],
  ["Cancel the order which failed.", "~~Drop each ticket which lapsed~~ now."],
  ["Sweep the porch which gathers leaves.", "<u>Clear every step which ices</u> early."],
  ["Oak elm.", "**Fir ash.** Yew."],
];

/** A body file's place in the body: a section's "x.md" before its "x.2.md". */
const place = (path: string): string =>
  path.replace(/(?:\.(\d+))?\.md$/u, (_, n?: string) => `.${(n ?? "1").padStart(3, "0")}`);
/** The body's lines with their anchors in the body's order, a line's pending changes (↳) after it. */
const shown = (file: string): string[] =>
  bodyFiles(file)
    .toSorted((a, b) => place(a).localeCompare(place(b)))
    .flatMap((p) => readFileSync(join(`${file}.ao`, p), "utf8").split("\n"))
    .filter((l) => l.trim() !== "");
/** Each written line as the folder reads it back, its anchor taken off. */
const readBack = (lines: readonly string[]): string[] =>
  lines.flatMap((l) => (/^\{[0-9a-z]{6}\} /u.test(l) ? [l.slice(9)] : []));
/** Each character with its marks, as the line's notation gives them. */
const marked = (line: string): string[] =>
  parseInline(line).tokens.flatMap((t) =>
    t.t === "text" ? Array.from(t.text, (ch) => `${ch}${[...t.marks].sort().join("")}`) : [t.t],
  );

/** The pairs' base lines as a file, each rewritten as written and saved; the folder's lines and a copy's after it. */
async function saved(pairs: readonly Pair[], track: boolean) {
  const file = wordFile("Notes.docx", pairs.map(([b]) => para(b)).join(""));
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.map((l) => {
      const pair = pairs.find(([b]) => l.endsWith(`} ${b}`));
      return pair === undefined ? l : `${l.slice(0, 9)}${pair[1]}`;
    }),
  );
  const s = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  const copy = copied(file, "Notes.docx");
  await runAo(["open", copy], {});
  return { exit: s.exit, folder: shown(file), copy: shown(copy) };
}

describe("a line with marks, saved", () => {
  for (const track of [false, true])
    it(`reads back as written, the spaces beside a kept word in its span included (${track ? "tracked" : "direct"})`, async () => {
      const s = await saved(CASES, track);
      const written = CASES.map(([, w]) => w);
      expect({ exit: s.exit, folder: readBack(s.folder), copy: readBack(s.copy) }).toEqual({
        exit: 0,
        folder: written,
        copy: written,
      });
    });

  it("tracked, strikes and types no word it keeps: only the formatting covers the whole span", async () => {
    const s = await saved(CASES.slice(0, 1), true);
    const pending = s.folder.filter((l) => /↳ your pending (insertion|deletion)/u.test(l));
    expect(pending.length).toBeGreaterThan(0);
    expect(pending.filter((l) => /\bwhich\b/u.test(l))).toEqual([]);
  });

  it("reads back as written over a set of made-up lines, direct and tracked", async () => {
    const pairs = madeLines(40, 7);
    for (const track of [false, true]) {
      const s = await saved(pairs, track);
      const want = pairs.map(([, w]) => marked(w));
      expect({ exit: s.exit, folder: readBack(s.folder).map(marked) }).toEqual({
        exit: 0,
        folder: want,
      });
      expect(readBack(s.copy).map(marked)).toEqual(want);
    }
  });
});

const OLD = [
  "amber",
  "basin",
  "cedar",
  "dune",
  "ember",
  "fern",
  "grove",
  "harbour",
  "inlet",
  "kettle",
];
const NEW = [
  "maple",
  "nectar",
  "orchid",
  "pebble",
  "quill",
  "ripple",
  "saffron",
  "thistle",
  "umber",
];
const MARKS = [
  ["**", "**"],
  ["*", "*"],
  ["~~", "~~"],
  ["<u>", "</u>"],
] as const;

/** A seeded stream of numbers in [0, 1). */
function stream(seed: number): () => number {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * `n` base lines of eight words, each rewritten keeping some of its words among new ones, with a marked span of whole
 * words and, inside it, another mark's span; the full stop inside the span when it reaches the last word, half the
 * time.
 */
function madeLines(n: number, seed: number): Pair[] {
  const r = stream(seed);
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(r() * xs.length)] as T;
  return Array.from({ length: n }, (_, k) => {
    const base = Array.from({ length: 8 }, () => pick(OLD));
    const words: string[] = [];
    for (const w of base) {
      if (r() < 0.45) words.push(w);
      if (r() < 0.45) words.push(pick(NEW));
    }
    while (words.length < 4) words.push(pick(NEW));
    const last = words.length - 1;
    const from = Math.floor(r() * words.length);
    const to = from + Math.floor(r() * (words.length - from));
    const outer = Math.floor(r() * MARKS.length);
    const inner = to - from >= 2 && r() < 0.6 ? from + 1 + Math.floor(r() * (to - from - 1)) : -1;
    const [open, close] = MARKS[outer] ?? MARKS[0];
    const [iOpen, iClose] = MARKS[(outer + 1 + Math.floor(r() * 3)) % MARKS.length] ?? MARKS[1];
    const stop = to === last && r() < 0.5;
    const text = words
      .map((w, i) => {
        const inside = i === inner ? `${iOpen}${w}${iClose}` : w;
        const end = i === to ? `${stop ? "." : ""}${close}` : "";
        return `${i === from ? open : ""}${inside}${end}`;
      })
      .join(" ");
    return [`${base.join(" ")} line ${k}.`, `${text}${stop ? "" : "."}`] as const;
  });
}
