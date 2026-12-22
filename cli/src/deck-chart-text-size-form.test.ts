// A chart's `text size:` line in the save that makes the chart: one size for every text, with `pt` or without, or a
// size by part, on a chart a new slide holds in a placeholder and on one in a box of its own, with the chart's other
// look lines; and a line under a chart that is none of its lines, which is named with the `text size:` line to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = {
  "a new slide's placeholder": `# slide · layout "Title and Content"\ntitle: Boats on the water\ncontent: chart column\n`,
  "a box of its own": `# slide · layout "Title Only"\ntitle: Boats on the water\nchart column · x 1.00 y 2.00 w 8.00 h 4.00\n`,
};
type Place = keyof typeof HEAD;
const DATA = "  categories: May · June · July\n";
const SERIES = `  series "Kayaks": 40 · 55 · 62`;

/** A new deck whose second slide has a chart in `place` with `lines` under it, after the save that made it. */
async function charted(
  place: Place,
  lines: string,
  series = SERIES,
): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
  const file = written("Boats.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/02.md"), `${HEAD[place]}${DATA}${series}\n${lines}`);
  return { file, ...(await ao("save", file)) };
}

/** The XML of the deck's chart. */
function chartXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
  const part = deck.model.kept.find((k) => k.kind === "chart")?.part;
  const x = part === undefined ? undefined : partXml(opened.doc, part);
  if (x?.ok !== true) throw new Error("the deck's chart does not read");
  return x.xml.text;
}

/** The sizes the chart's part gives its category axis and its data labels, in points. */
function sizes(file: string): Record<string, number[]> {
  const xml = chartXml(file);
  const of = (el: string): number[] => {
    const block = new RegExp(`<c:${el}>[\\s\\S]*?</c:${el}>`, "u").exec(xml)?.[0] ?? "";
    return [...new Set([...block.matchAll(/\ssz="(\d+)"/gu)].map((m) => Number(m[1]) / 100))];
  };
  return { axis: of("catAx"), labels: of("dLbls") };
}

const places = Object.keys(HEAD) as Place[];

describe("a new chart's `text size:` line, in the save that makes the chart", () => {
  it.each(places.flatMap((p) => ["16", "16 pt"].map((size) => [size, p] as const)))(
    "`%s` sizes every text of a chart in %s",
    async (size, place) => {
      const { file, exit, text } = await charted(place, `  text size: ${size}\n`);
      expect({ exit, ...sizes(file) }, text).toEqual({ exit: 0, axis: [16], labels: [16] });
      expect(readFileSync(slidePath(file, 2), "utf8")).toContain(
        "  text size: category axis 16 pt · data labels 16 pt\n",
      );
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    },
  );

  it.each(places)("sizes the text it names and leaves the others of a chart in %s", async (place) => {
    const plain = sizes((await charted(place, "")).file);
    const { file, exit, text } = await charted(place, "  text size: data labels 17 pt\n");
    expect({ exit, ...sizes(file) }, text).toEqual({ exit: 0, axis: plain.axis, labels: [17] });
  });

  it("gives a text named beside a size for every text its own size", async () => {
    const { file, exit, text } = await charted("a new slide's placeholder", "  text size: data labels 20 pt · 15 pt\n");
    expect({ exit, ...sizes(file) }, text).toEqual({ exit: 0, axis: [15], labels: [20] });
  });

  it("goes with the series' colour and the value axis of a chart in a new slide's placeholder", async () => {
    const { file, exit, text } = await charted(
      "a new slide's placeholder",
      "  text size: 16 pt\n  value axis: 0 to 80\n",
      `${SERIES} · colour accent3`,
    );
    const xml = chartXml(file);
    expect({ exit, ...sizes(file) }, text).toEqual({ exit: 0, axis: [16], labels: [16] });
    expect(xml).toContain('<c:max val="80"/><c:min val="0"/>');
    expect(/<c:ser>[\s\S]*?<c:spPr>[\s\S]*?<\/c:spPr>/u.exec(xml)?.[0]).toContain('val="accent3"');
  });

  it("names a part no chart has and one this chart does not draw, and makes the chart", async () => {
    const none = await charted("a box of its own", "  text size: labels 16 pt\n");
    expect(none.exit, none.text).toBe(1);
    expect(none.text).toMatch(/line 6: .*no text named labels: .*data labels.*`16 pt`/u);
    const undrawn = await charted("a box of its own", "  text size: legend 16 pt\n");
    expect(undrawn.exit, undrawn.text).toBe(1);
    expect(undrawn.text).toMatch(/line 6: .*draws no legend.*category axis, data labels/u);
    expect(sizes(undrawn.file).axis).toHaveLength(1);
  });
});

describe("the `text size:` line of a chart that stands", () => {
  it.each(["16", "16 pt"])("`%s` sizes every text of the chart", async (size) => {
    const { file } = await charted("a new slide's placeholder", "");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}text size: .*$/mu, `  text size: ${size}`));
    const saved = await ao("save", file);
    expect({ exit: saved.exit, ...sizes(file) }, saved.text).toEqual({ exit: 0, axis: [16], labels: [16] });
  });
});

describe("a line under a chart that is none of its lines", () => {
  const FORM = "`text size: data labels 16 pt`, or `text size: 16 pt` for every text of the chart";

  it.each(places)("a size typed under a new chart in %s is named with the form that sets it", async (place) => {
    const { exit, text } = await charted(place, "  labels 16 pt\n");
    expect(exit, text).toBe(1);
    expect(text).toMatch(/line 6: .*"labels 16 pt" is no line of a chart/u);
    expect(text).toContain(FORM);
  });

  it("a size typed under a chart that stands is named so too, and the form it names is taken", async () => {
    const { file } = await charted("a new slide's placeholder", "");
    const path = slidePath(file, 2);
    const was = readFileSync(path, "utf8");
    writeFileSync(path, was.replace(/^ {2}series .*$/mu, (l) => `${l}\n  labels 16 pt`));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain(FORM);
    expect(saved.text).not.toContain("no tool here changes it");
    writeFileSync(path, was.replace(/^ {2}text size: .*$/mu, "  text size: data labels 16 pt"));
    const again = await ao("save", file);
    expect({ exit: again.exit, labels: sizes(file).labels }, again.text).toEqual({ exit: 0, labels: [16] });
  });

  it.each(["tick marks: outside", "y axis: hidden", "gap width: 40"])("a setting no save has, `%s`, is told what a chart takes, not to go in a text box", async (line) => {
    const { exit, text } = await charted("a new slide's placeholder", `  ${line}\n`);
    expect(exit, text).toBe(1);
    const said = text.split("\n").find((l) => l.includes(`"${line}"`)) ?? "";
    expect(said).toMatch(/^- slides\/02\.md line 6: .*`legend:`, `number format:`, `value axis:`/u);
    expect(said).not.toContain("text box");
  });

  it("other words under a new chart are named, where they were dropped with no word", async () => {
    const { exit, text } = await charted("a new slide's placeholder", "  More boats each month\n");
    expect(exit, text).toBe(1);
    expect(text).toMatch(/line 6: .*"More boats each month" is no line of a chart.*`text box`/u);
  });
});
