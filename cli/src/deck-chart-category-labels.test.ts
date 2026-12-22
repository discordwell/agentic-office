// A slide's chart that first gets a value below zero has its categories' names moved to its low end, as a new chart's
// are: at the axis they would be drawn over the bar. The receipt says so, and the chart's `labels:` line shows and sets
// where they stand.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** A chart of this kind and these values on slide 2. */
async function charted(values: string, kind = "column"): Promise<string> {
  const { file } = await newDeck(
    [
      '# slide · layout "Title and Content"',
      "title: Quince picked",
      `content: chart ${kind}`,
      "  categories: 2031 · 2032 · 2033",
      `  series "Change": ${values}`,
      "  alt: Change",
    ].join("\n"),
  );
  return file;
}

const labelsAt = (file: string): string | null =>
  /<c:catAx>.*?<c:tickLblPos\b[^>]*\bval="(\w+)"/su.exec(chartXmlOf(file))?.[1] ?? null;
const text = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const values = (file: string, to: string): void =>
  edit(file, 2, /^ {2}series "Change"/u, (l) => l.replace(/: .*? · colour/u, `: ${to} · colour`));
/** `line` put under the chart's series. */
const added = (file: string, line: string): void =>
  writeFileSync(slidePath(file, 2), text(file).replace(/^ {2}series .*$/mu, (l) => `${l}\n  ${line}`));

async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

describe("the categories' names of a chart", () => {
  it.each(["column", "bar", "line"])("go to the low end of a %s chart that first gets a value below zero", async (kind) => {
    const file = await charted("6 · 9 · 4", kind);
    expect(labelsAt(file)).toBe("nextTo");
    expect(text(file)).not.toMatch(/^ {2}labels: /mu);
    values(file, "-12 · 9 · 4");
    const receipt = await saved(file);
    expect(labelsAt(file)).toBe("low");
    expect(receipt).toMatch(/categories' names now stand at .* `labels: low`/u);
    expect(text(file)).toMatch(/^ {2}labels: low$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("stay where they stand when no value goes below zero, or one did before", async () => {
    const file = await charted("6 · 9 · 4");
    values(file, "7 · 9 · 4");
    expect(await saved(file)).not.toContain("names now stand");
    expect(labelsAt(file)).toBe("nextTo");
    const low = await charted("-6 · 9 · 4");
    edit(low, 2, /^ {2}labels: low$/u, () => "  labels: next to axis");
    await saved(low);
    values(low, "-7 · 9 · 4");
    expect(await saved(low)).not.toContain("names now stand");
    expect(labelsAt(low)).toBe("nextTo");
  });

  it("stand where a labels line put under the chart says, and at the axis again once it is deleted", async () => {
    const file = await charted("6 · 9 · 4");
    added(file, "labels: low");
    expect(await saved(file)).toContain("categories' names set at the low end");
    expect(labelsAt(file)).toBe("low");
    edit(file, 2, /^ {2}labels: low$/u, () => "  labels: high");
    await saved(file);
    expect(labelsAt(file)).toBe("high");
    writeFileSync(slidePath(file, 2), text(file).replace(/^ {2}labels: high\n/mu, ""));
    await saved(file);
    expect(labelsAt(file)).toBe("nextTo");
  });

  it("stand where the line says in the save that gives the value below zero", async () => {
    const file = await charted("6 · 9 · 4");
    values(file, "-12 · 9 · 4");
    added(file, "labels: next to axis");
    expect(await saved(file)).not.toContain("names now stand");
    expect(labelsAt(file)).toBe("nextTo");
  });

  it("stand where a new chart's line says", async () => {
    const { file, saved: receipt } = await newDeck(
      '# slide · layout "Title and Content"\ntitle: Quince picked\ncontent: chart column\n  categories: 2031 · 2032\n  series "Change": 6 · 9\n  labels: low\n  alt: Change',
    );
    expect(receipt).not.toContain("ot written");
    expect(labelsAt(file)).toBe("low");
  });
});

describe("a labels line that is no place for them", () => {
  it.each([
    ["none", "labels: low"],
    ["left", "labels: low"],
    ["16 pt", "text size: "],
  ])("%s is not written, and is told what to write", async (said, write) => {
    const file = await charted("6 · 9 · 4");
    added(file, `labels: ${said}`);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(write);
    expect(labelsAt(file)).toBe("nextTo");
  });

  it("of a pie, which has no axis, is named as one the chart does not take", async () => {
    const file = await charted("6 · 9 · 4", "pie");
    added(file, "labels: low");
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/a pie has no axis|draws no category axis/u);
  });
});
