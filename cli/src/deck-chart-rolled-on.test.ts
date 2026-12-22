// A deck chart rolled on, June's numbers in and April's out, with every name at another place than it had: new data in
// the same places, so the labels, the colours and the lines stay where they were drawn. A series taken out or put in
// among others that stay goes with its look, as they do with theirs. The receipt says which of the two it was.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const MONTHS: Readonly<Record<string, readonly [values: string, colour: string]>> = {
  April: ["10 · 20", "C9C2B5"],
  May: ["11 · 21", "8A7F6D"],
  June: ["12 · 22", "233D4D"],
};
const line = (name: string, colour: string | null, values = MONTHS[name]?.[0] ?? ""): string =>
  `  series "${name}": ${values}${colour === null ? "" : ` · colour ${colour}`}`;

/** A deck whose chart draws `names`, each with a dash of its own on its outline, and the last alone with its values. */
async function charted(names: readonly string[], values: Readonly<Record<string, string>> = {}, format = ""): Promise<string> {
  const series = names.map((n) => line(n, MONTHS[n]?.[1] ?? null, values[n]));
  const slide = ['# slide · layout "Title and Content"', "title: Jars by quay", "content: chart column", "  categories: Goole · Leith", ...series, ...(format === "" ? [] : [`  number format: ${format}`]), "  alt: Jars"];
  const { file: plain } = await newDeck(slide.join("\n"));
  let k = 0;
  const looked = withChartXml(new Uint8Array(readFileSync(plain)), (xml) =>
    xml.replace(/<c:ser>.*?<\/c:ser>/gsu, (ser) => {
      k++;
      const dashed = ser.replace(/(<c:spPr>.*?)(<a:ln\b.*?<\/a:ln>)?(<\/c:spPr>)/su, (_, a: string, _ln, b: string) => `${a}<a:ln><a:prstDash val="${["dash", "dot", "lgDash"][k - 1] ?? ""}"/></a:ln>${b}`);
      return k === names.length ? dashed : dashed.replace(/<c:dLbls>.*?<\/c:dLbls>/su, "");
    }),
  );
  const file = written("Jars looked.pptx", looked);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The chart's series in the order it draws them: name, colour, dash, whether its values are written, values. */
const drawn = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s]) => {
    const one = (re: RegExp): string => re.exec(s)?.[1] ?? "-";
    const values = [...one(/<c:val>(.*?)<\/c:val>/su).matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1]).join(" ");
    const labelled = /<c:showVal val="1"\/>/u.test(s) ? "labelled" : "plain";
    return [one(/<c:tx>.*?<c:v>([^<]*)/su), one(/<c:spPr>.*?val="([^"]*)"/su), one(/<a:prstDash val="([^"]*)"/u), labelled, values].join(" · ");
  });

/** The chart's series lines as `lines`, saved; a second save finds nothing left. */
async function saved(file: string, lines: readonly string[]): Promise<string> {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8").split("\n");
  const at = text.findIndex((l) => l.startsWith("  series "));
  const had = text.filter((l) => l.startsWith("  series ")).length;
  text.splice(at, had, ...lines);
  writeFileSync(path, text.join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

const PLACES = "new data in the same places, so labels, colours, lines and marks stay with the place";
const NAMES = "the look of each series that stays goes with its name";

describe("a deck chart whose series names all move on", () => {
  it("keeps the labels and the colours at their places", async () => {
    const file = await charted(["April", "May"]);
    expect(drawn(file)).toEqual(["April · C9C2B5 · dash · plain · 10 20", "May · 8A7F6D · dot · labelled · 11 21"]);
    const said = await saved(file, [line("May", "C9C2B5"), line("June", "8A7F6D")]);
    expect(drawn(file)).toEqual(["May · C9C2B5 · dash · plain · 11 21", "June · 8A7F6D · dot · labelled · 12 22"]);
    expect(said).toContain(PLACES);
    expect(said).not.toContain("coloured");
  });

  it("does so where the lines that stay were moved up whole and the new one names no colour, and says so", async () => {
    const file = await charted(["April", "May"]);
    const said = await saved(file, [line("May", "8A7F6D"), line("June", null)]);
    expect(drawn(file)).toEqual(["May · C9C2B5 · dash · plain · 11 21", "June · 8A7F6D · dot · labelled · 12 22"]);
    expect(said).toMatch(/"May" is drawn in C9C2B5, its place's colour, and not in the 8A7F6D that came with its line/u);
  });

  it("writes every colour the lines give where the new one gives its own", async () => {
    const file = await charted(["April", "May"]);
    await saved(file, [line("May", "8A7F6D"), line("June", "1D6B45")]);
    expect(drawn(file)).toEqual(["May · 8A7F6D · dash · plain · 11 21", "June · 1D6B45 · dot · labelled · 12 22"]);
  });

  it("rolls back as it rolls on, with three series", async () => {
    const file = await charted(["April", "May", "June"]);
    const said = await saved(file, [line("March", "C9C2B5", "9 · 19"), line("April", "8A7F6D"), line("May", "233D4D")]);
    expect(drawn(file)).toEqual(["March · C9C2B5 · dash · plain · 9 19", "April · 8A7F6D · dot · plain · 10 20", "May · 233D4D · lgDash · labelled · 11 21"]);
    expect(said).toContain(PLACES);
  });

  it("keeps the stored numbers of the series that moved, which its format draws rounded", async () => {
    const file = await charted(["April", "May"], { April: "10.2% · 20.4%", May: "11.4% · 21.3%" }, "0%");
    const [april = "", may = ""] = readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => l.startsWith("  series "));
    expect(april).toContain("10% · 20%");
    await saved(file, [april.replace("April", "May").replace("10% · 20%", "11% · 21%"), may.replace("May", "June").replace("11% · 21%", "12% · 22%")]);
    expect(drawn(file).map((s) => s.split(" · ").at(-1))).toEqual(["0.114 0.213", "0.12 0.22"]);
  });

  it("puts names alone right over numbers that stay, stored as they were", async () => {
    const file = await charted(["April", "May"], { April: "10.2% · 20.4%", May: "11.4% · 21.3%" }, "0%");
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => l.startsWith("  series "));
    await saved(file, lines.map((l) => (l.includes("April") ? l.replace("April", "May") : l.replace("May", "June"))));
    expect(drawn(file)).toEqual(["May · C9C2B5 · dash · plain · 0.102 0.204", "June · 8A7F6D · dot · labelled · 0.114 0.213"]);
  });
});

describe("a deck chart whose other series stay", () => {
  it("takes the look along with the name when the first is taken out", async () => {
    const file = await charted(["April", "May", "June"]);
    const said = await saved(file, [line("May", "8A7F6D"), line("June", "233D4D")]);
    expect(drawn(file)).toEqual(["May · 8A7F6D · dot · plain · 11 21", "June · 233D4D · lgDash · labelled · 12 22"]);
    expect(said).toContain(NAMES);
  });

  it("does so when one in the middle is taken out and another added, the first at its place", async () => {
    const file = await charted(["April", "May", "June"]);
    const said = await saved(file, [line("April", "C9C2B5"), line("June", "233D4D"), line("July", "1D6B45", "13 · 23")]);
    expect(drawn(file).slice(0, 2)).toEqual(["April · C9C2B5 · dash · plain · 10 20", "June · 233D4D · lgDash · labelled · 12 22"]);
    expect(said).toContain(NAMES);
  });

  it("says nothing of looks where values alone change", async () => {
    const file = await charted(["April", "May"]);
    const said = await saved(file, [line("April", "C9C2B5", "10 · 24"), line("May", "8A7F6D")]);
    expect(said).not.toContain(PLACES);
    expect(said).not.toContain(NAMES);
  });
});
