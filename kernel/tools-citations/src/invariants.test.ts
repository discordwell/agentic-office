// Properties over generated answers. A seeded generator keeps every run the same, so a failure reproduces.
import { expect, test } from "vitest";
import { parseMarkers, splitSentences } from "./index.ts";

function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const WORDS = [
  "the",
  "rule",
  "Class",
  "A",
  "reported",
  "within",
  "4.5",
  "hours",
  "e.g.",
  "U.S.C.",
  "§",
  "64-310.4(b)",
  "Dr.",
  "J.",
  "Ortiz",
  "No.",
  "117",
  "etc.",
  "\u{1F4DC}",
  "café",
  "`code. [^S3]`",
  '"quoted words"',
  "“curly words”",
  "\\[^S4]",
  "(see",
  "above)",
  "v.",
  "Jones",
];

function answer(next: () => number): string {
  const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)] as T;
  const sentence = (): string => {
    const parts: string[] = [];
    const length = 1 + Math.floor(next() * 9);
    for (let i = 0; i < length; i++) {
      parts.push(pick(WORDS));
      if (next() < 0.15) parts[parts.length - 1] += `[^S${1 + Math.floor(next() * 20)}]`;
    }
    const end = pick([".", "!", "?", ".", ".", ""]);
    const marker =
      next() < 0.5 ? pick(["[^S1]", "[^S2,S3]", '[^S5 "pin. Words"]', " [^S6]", "[^S7][^S8]"]) : "";
    return `${parts.join(" ")}${end}${marker}`;
  };
  const paragraph = (): string =>
    Array.from({ length: 1 + Math.floor(next() * 4) }, sentence).join(pick([" ", "\n"]));
  const blocks: string[] = [];
  const count = 1 + Math.floor(next() * 6);
  for (let i = 0; i < count; i++) {
    const kind = pick(["p", "p", "p", "h", "li", "ol", "quote", "table", "fence", "indented"]);
    if (kind === "p") blocks.push(paragraph());
    else if (kind === "h") blocks.push(`## ${sentence()}`);
    else if (kind === "li") blocks.push(`- ${paragraph()}\n- ${sentence()}`);
    else if (kind === "ol") blocks.push(`1. ${sentence()}\n2. ${sentence()}`);
    else if (kind === "quote") blocks.push(`> ${paragraph().replaceAll("\n", "\n> ")}`);
    else if (kind === "table")
      blocks.push(`| a | b |\n|---|---|\n| ${sentence()} | ${sentence()} |`);
    else if (kind === "fence") blocks.push(`\`\`\`\n${sentence()}\n\`\`\``);
    else blocks.push(`    ${sentence()}`);
  }
  return blocks.join(pick(["\n\n", "\r\n\r\n", "\n\n\n"]));
}

const CASES = 400;

test("sentences are ordered, disjoint, non-empty, and trimmed", () => {
  for (let seed = 1; seed <= CASES; seed++) {
    const text = answer(random(seed));
    let previousEnd = 0;
    for (const s of splitSentences(text)) {
      expect(s.start, `seed ${seed}`).toBeGreaterThanOrEqual(previousEnd);
      expect(s.end, `seed ${seed}`).toBeGreaterThan(s.start);
      expect(s.end, `seed ${seed}`).toBeLessThanOrEqual(text.length);
      expect(/\s/.test(text[s.start] as string), `seed ${seed}`).toBe(false);
      expect(/\s/.test(text[s.end - 1] as string), `seed ${seed}`).toBe(false);
      previousEnd = s.end;
    }
  }
});

test("every marker sits in one sentence, and its span runs inside that sentence up to it", () => {
  for (let seed = 1; seed <= CASES; seed++) {
    const text = answer(random(seed));
    const sentences = splitSentences(text);
    for (const m of parseMarkers(text)) {
      const holders = sentences.filter((s) => m.offset >= s.start && m.end <= s.end);
      expect(holders, `seed ${seed} at ${m.offset}`).toHaveLength(1);
      expect(m.span.start, `seed ${seed}`).toBeGreaterThanOrEqual(
        (holders[0] as { start: number }).start,
      );
      expect(m.span.end, `seed ${seed}`).toBeLessThanOrEqual(m.offset);
      expect(m.span.start, `seed ${seed}`).toBeLessThanOrEqual(m.span.end);
    }
  }
});

test("a marker's own text parses alone to the same handles and pin quote", () => {
  for (let seed = 1; seed <= CASES; seed++) {
    const text = answer(random(seed));
    for (const m of parseMarkers(text)) {
      const alone = parseMarkers(`Claim.${text.slice(m.offset, m.end)}`);
      expect(
        alone.map((a) => a.handles),
        `seed ${seed}`,
      ).toEqual([m.handles]);
      const ownPin = text.slice(m.offset, m.end).includes('"') ? m.pinQuote : null;
      expect(alone[0]?.pinQuote === ownPin || ownPin === null, `seed ${seed}`).toBe(true);
    }
  }
});

test("the same answer inside a fence has no markers and no sentences", () => {
  for (let seed = 1; seed <= CASES; seed++) {
    const text = answer(random(seed)).replaceAll("```", "~~~");
    const fenced = `\`\`\`\`\n${text}\n\`\`\`\``;
    expect(parseMarkers(fenced), `seed ${seed}`).toEqual([]);
    expect(splitSentences(fenced), `seed ${seed}`).toEqual([]);
  }
});

test("a block appended after an answer changes nothing before it", () => {
  for (let seed = 1; seed <= CASES; seed++) {
    const text = answer(random(seed));
    if (text.includes("```") || /^ {4}/m.test(text)) continue;
    const longer = `${text}\n\nA closing paragraph.[^S9]`;
    const before = parseMarkers(text);
    expect(parseMarkers(longer).slice(0, before.length), `seed ${seed}`).toEqual(before);
  }
});
