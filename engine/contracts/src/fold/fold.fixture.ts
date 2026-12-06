// The folding checks as functions of their run counts, so a caller picks how many cases run. Inputs
// come from a fixed seed, so a failure names a case that reruns. Each returns what went wrong.
import { closestMiss, foldLookalikes, foldMap } from "./index.ts";

function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = Math.imul(a ^ (a >>> 15), a | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const LOOKALIKES = Array.from("‘’‚‛′ʼ“”„‟″‐‑‒–—―−   　​­…");
const ALPHABET = [...LOOKALIKES, ...Array.from("abcdefghijKLMNOPéÉßΣσ'\"- .,;:0123456789")];

function draw(r: () => number, length: number): string {
  return Array.from({ length }, () => ALPHABET[Math.floor(r() * ALPHABET.length)] ?? "a").join("");
}

export const fold = (s: string): string => foldLookalikes(s).folded;

function bmp(): string[] {
  const out: string[] = [];
  for (let c = 0; c <= 0xffff; c++) if (c < 0xd800 || c > 0xdfff) out.push(String.fromCharCode(c));
  return out;
}

/** Folding twice is folding once, on every BMP character and on `texts` seeded texts. */
export function idempotenceProblems(texts: number): string[] {
  const r = random(20261120);
  return [...bmp(), ...Array.from({ length: texts }, () => draw(r, 1 + Math.floor(r() * 40)))]
    .filter((s) => fold(fold(s)) !== fold(s))
    .map((s) => JSON.stringify(s));
}

/** Every cased character folds to itself. */
export function caseProblems(): string[] {
  return bmp()
    .filter((c) => c.toLowerCase() !== c.toUpperCase())
    .filter((c) => fold(c) !== c)
    .map((c) => `U+${c.charCodeAt(0).toString(16)}`);
}

/** `count` seeded misses, each one character changed: the miss names that character. */
export function missProblems(count: number): string[] {
  const r = random(7);
  const wrong: string[] = [];
  for (let k = 0; k < count; k++) {
    const words = Array.from({ length: 12 }, () =>
      draw(r, 3 + Math.floor(r() * 6)).replaceAll(" ", "a"),
    );
    const block = words.join(" ");
    const from = Math.floor(r() * (block.length - 14));
    const expectText = block.slice(from, from + 10 + Math.floor(r() * 4));
    const at = Math.floor(r() * expectText.length);
    const given = `${expectText.slice(0, at)}§${expectText.slice(at + 1)}`;
    if (foldMap(block).folded.includes(foldMap(given).folded)) continue;
    const miss = closestMiss(block, given);
    if (miss === null || !miss.differs.includes('expect has "§" (U+00A7)'))
      wrong.push(`${JSON.stringify(block)} / ${JSON.stringify(given)}: ${JSON.stringify(miss)}`);
  }
  return wrong;
}
