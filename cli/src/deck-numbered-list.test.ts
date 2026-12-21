// Lines typed `1.`, `2.`, `3.` (or `1)`, `a.`, `a)`) where a slide draws bullets are a numbered list: PowerPoint's own
// numbering draws each number once, a standing list is numbered or bulleted again by what stands before its lines, and
// the folder shows it as it was typed. One such line alone is words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 holds these lines in its content, saved, and what the save said. */
async function listOf(...lines: string[]): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
  const file = written("Skep hives.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const slide = [`# slide · layout "${layout}"`, "title: Skep hives", "content:", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
  return { file, ...(await ao("save", file)) };
}

/** Each paragraph of slide 2's content in the saved file: what draws its bullet, `auto type start`, and its words. */
function paragraphs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:p>.*?<\/a:p>/gsu)].flatMap(([p]) => {
    const words = [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
    if (words === "Skep hives" || /^\d*$/u.test(words)) return [];
    const auto = /<a:buAutoNum type="(\w+)"(?: startAt="(\d+)")?\/>/u.exec(p);
    const mark = auto !== null ? `${auto[1] ?? ""} ${auto[2] ?? "1"}` : p.includes("<a:buNone/>") ? "none" : "bullet";
    return [`${mark}: ${words}`];
  });
}

/** The content's lines as slide 2's file shows them, without their anchors; its ⚑ lines among them. */
function shown(file: string): string[] {
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = lines.findIndex((l) => /^\{[a-z0-9]+\} content\b/u.test(l));
  const end = lines.findIndex((l, k) => k > at && !l.startsWith("  "));
  return lines
    .slice(at + 1, end)
    .filter((l) => !l.includes("of the slide is empty"))
    .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
}

/** Slide 2's file with each line of its content put through `to`, by its place among them. */
function relined(file: string, to: (line: string, k: number) => string): void {
  const path = slidePath(file, 2);
  let k = 0;
  const text = readFileSync(path, "utf8").replace(/^ +\{[a-z0-9]+\} (?:•|\d+\.|[a-z]\)) .*$/gmu, (l) => to(l, k++));
  writeFileSync(path, text);
}

it("numbers a new slide's lines typed 1. 2. 3. and shows them so", async () => {
  const { file, text, exit } = await listOf("  1. Plait the straw", "  2. Bind the rim", "  3. Smoke the skep");
  expect({ exit, refused: /not written/iu.test(text), saved: paragraphs(file), folder: shown(file) }).toEqual({
    exit: 0,
    refused: false,
    saved: ["arabicPeriod 1: Plait the straw", "arabicPeriod 1: Bind the rim", "arabicPeriod 1: Smoke the skep"],
    folder: ["  1. Plait the straw", "  2. Bind the rim", "  3. Smoke the skep"],
  });
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("counts from the number a list is typed to start with, sub-points by letters", async () => {
  const { file } = await listOf(
    "  Still to do:",
    "  4. Plait the straw",
    "    a) in the round",
    "    b) with bramble",
    "  5. Bind the rim",
  );
  expect({ saved: paragraphs(file), folder: shown(file) }).toEqual({
    saved: [
      "none: Still to do:",
      "arabicPeriod 4: Plait the straw",
      "alphaLcParenR 1: in the round",
      "alphaLcParenR 1: with bramble",
      "arabicPeriod 4: Bind the rim",
    ],
    folder: ["  Still to do:", "  4. Plait the straw", "    a) in the round", "    b) with bramble", "  5. Bind the rim"],
  });
});

it("numbers a standing slide's bullets, other words typed in the same save too, and gives them their bullets back", async () => {
  const { file } = await listOf("  • Plait the straw", "  • Bind the rim", "  • Smoke the skep");
  relined(file, (l, k) => l.replace("• ", `${k + 1}. `).replace("Bind the rim", "Bind both rims"));
  const numbered = await ao("save", file);
  expect({ exit: numbered.exit, saved: paragraphs(file), folder: shown(file) }).toEqual({
    exit: 0,
    saved: ["arabicPeriod 1: Plait the straw", "arabicPeriod 1: Bind both rims", "arabicPeriod 1: Smoke the skep"],
    folder: ["  1. Plait the straw", "  2. Bind both rims", "  3. Smoke the skep"],
  });
  relined(file, (l) => l.replace(/\d\. /u, "• "));
  const back = await ao("save", file);
  expect({ exit: back.exit, saved: paragraphs(file), folder: shown(file) }).toEqual({
    exit: 0,
    saved: ["bullet: Plait the straw", "bullet: Bind both rims", "bullet: Smoke the skep"],
    folder: ["  • Plait the straw", "  • Bind both rims", "  • Smoke the skep"],
  });
});

it("counts a list on as lines are added to it and taken from it, whatever numbers its other lines still show", async () => {
  const { file } = await listOf("  1. Plait the straw", "  2. Bind the rim");
  relined(file, (l, k) => (k === 1 ? `${l}\n  3. Smoke the skep\n  Hang it high` : l));
  await ao("save", file);
  expect(shown(file)).toEqual(["  1. Plait the straw", "  2. Bind the rim", "  3. Smoke the skep", "  4. Hang it high"]);
  relined(file, (l, k) => (k === 0 ? "" : l));
  const saved = await ao("save", file);
  expect({ exit: saved.exit, folder: shown(file) }).toEqual({
    exit: 0,
    folder: ["  1. Bind the rim", "  2. Smoke the skep", "  3. Hang it high"],
  });
});

it("keeps the number of one line alone, and a year, as words", async () => {
  const { file } = await listOf("  • Plait the straw", "  2031. A good year for clover", "  1. Bind the rim");
  expect(paragraphs(file)).toEqual(["bullet: Plait the straw", "none: 2031. A good year for clover", "none: 1. Bind the rim"]);
});
