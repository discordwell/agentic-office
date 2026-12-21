// deck.md counts a slide's ⚑ as the slide's own file prints them, line for line: at ao open, where words that run past
// an unseen box onto empty slide carry none and the box's line says how far they run, and after a save, whose ⚑ on
// words its narrower box breaks count too. That fact is read as nothing on a line copied or changed with it. An
// overflow a save made keeps its ⚑, and stays a fault to answer, at the saves after it and when the folder is opened
// again; one another program put in the file since is the deck's own, and is no fault a save is to answer.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

const words = (id: number, text: string, size: number, at: ReturnType<typeof box>): GPiece => ({
  kind: "shape",
  name: `Words ${id}`,
  textBox: true,
  box: at,
  body: { paras: [{ runs: [{ text, size }] }], autofit: "none" },
});

/** Slide 1: large words taller than their box, over empty slide. Slide 2: words over a second box, and a third box. */
function deck(): string {
  const bytes = writePptx({
    title: "Sagger tally",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [title("Sagger tally"), words(2, "bisque first, raku if we must", 110, box(0.9, 2.1, 11.5, 3.4))],
      },
      {
        layout: "Title Only",
        pieces: [
          title("Raku by dusk"),
          words(2, "nine pots of the slow bisque stand on the lower bats until dusk", 18, box(0.9, 2, 3, 0.4)),
          words(3, "raku takes two hours", 18, box(0.9, 2.45, 3, 0.8)),
          words(4, "groundhog earthenware", 18, box(8, 2, 4, 2)),
        ],
      },
    ],
    charts: [],
    media: [],
  });
  return written("Sagger.pptx", bytes);
}

/** For each slide, the ⚑ deck.md counts on its line and the ⚑ lines its own file prints. */
function counts(file: string): { counted: number[]; printed: number[] } {
  const listed = readFileSync(join(`${file}.ao`, "deck.md"), "utf8").match(/^slides\/.*$/gmu) ?? [];
  const n = readdirSync(join(`${file}.ao`, "slides")).length;
  return {
    counted: listed.map((l) => Number(/ · (\d+) ⚑$/u.exec(l)?.[1] ?? 0)),
    printed: Array.from({ length: n }, (_, i) => readFileSync(slidePath(file, i + 1), "utf8").match(/^ *⚑/gmu)?.length ?? 0),
  };
}

const LARGE = /^\{[a-z0-9]+\} text box .*: bisque first/u;
const PAST = / · needs \d\.\d\d in, \d\.\d\d in past its box onto empty slide · /u;

it("counts no ⚑ for words past their box onto empty slide, and the box's line says how far they run", async () => {
  const file = deck();
  expect((await ao("open", file)).exit).toBe(0);
  const { counted, printed } = counts(file);
  expect(counted[0]).toBe(0);
  expect(counted).toEqual(printed);
  expect(counted[1]).toBeGreaterThan(0);
  const line = readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => LARGE.test(l));
  expect(line).toMatch(PAST);
});

it("counts the ⚑ a save prints: words its narrower box breaks, and words it made run farther", async () => {
  const file = deck();
  await ao("open", file);
  edit(file, 1, LARGE, (l) => l.replace(" h 3.40 ", " h 2.60 "));
  edit(file, 2, /: groundhog earthenware$/u, (l) => l.replace(" w 4.00 ", " w 1.00 "));
  const saved = await ao("save", file);
  expect(saved.text).toContain("2 changes written");
  expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/^ {2}⚑ overflows by \d\.\d\d in \(needs \d\.\d\d in\)/mu);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^ {2}⚑ ".*" breaks "/mu);
  const { counted, printed } = counts(file);
  expect(counted).toEqual(printed);
});

it("reads the fact as nothing on a copied slide's line and on a copied box's", async () => {
  const file = deck();
  await ao("open", file);
  const text = readFileSync(slidePath(file, 1), "utf8");
  const line = (text.split("\n").find((l) => LARGE.test(l)) ?? "").replace(" · autofit off", "");
  expect(line).toMatch(PAST);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), text.replace("bisque first", "raku first"));
  writeFileSync(slidePath(file, 2), `${readFileSync(slidePath(file, 2), "utf8").trimEnd()}\n${line.replace(/^\{[a-z0-9]+\} /u, "").replace(/: .*$/u, ": glaze")}\n`);
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  expect(await reread(file, 2)).toContain(": raku first");
  expect(await reread(file, 3)).toContain(": glaze\n");
  const { counted, printed } = counts(file);
  expect(counted).toEqual(printed);
});

it("keeps the ⚑ and the fault of an overflow a save made at a save that changes another slide, until it is cleared", async () => {
  const file = deck();
  await ao("open", file);
  edit(file, 1, LARGE, (l) => l.replace(" h 3.40 ", " h 2.60 "));
  const made = await ao("save", file);
  const fault = /^- slides\/01-[a-z0-9]+\.md line \d+ \{[a-z0-9]+\} text box: ⚑ overflows by /mu;
  const faults = (text: string): string => text.slice(Math.max(0, text.indexOf("Faults new since ao open")));
  expect(faults(made.text)).toMatch(fault);
  edit(file, 2, /: Raku by dusk$/u, (l) => l.replace("dusk", "noon"));
  const later = await ao("save", file);
  expect(faults(later.text)).toMatch(fault);
  expect(counts(file)).toEqual({ counted: [1, expect.any(Number)], printed: [1, expect.any(Number)] });
  edit(file, 1, LARGE, (l) => l.replace(" h 2.60 ", " h 3.40 "));
  const cleared = await ao("save", file);
  expect(faults(cleared.text)).not.toMatch(fault);
  expect(counts(file).printed[0]).toBe(0);
  expect(readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => LARGE.test(l))).toMatch(PAST);
});

it("keeps the ⚑ of an overflow a save made when the folder is opened again", async () => {
  const file = deck();
  await ao("open", file);
  edit(file, 1, LARGE, (l) => l.replace(" h 3.40 ", " h 2.60 "));
  await ao("save", file);
  expect((await ao("open", file)).exit).toBe(0);
  const { counted, printed } = counts(file);
  expect({ counted: counted[0], printed: printed[0] }).toEqual({ counted: 1, printed: 1 });
  expect(readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => LARGE.test(l))).not.toMatch(PAST);
});

it("calls no fault of a save an overflow another program put in the file since ao open", async () => {
  const file = deck();
  await ao("open", file);
  // The third box of slide 2, one line of 18 pt, made lower than its words by another program.
  const lower = (xml: string): string =>
    xml.replace(/(<a:ext cx="\d+" cy=")1828800("\/>(?:(?!<p:sp>).)*groundhog earthenware)/su, "$1182880$2");
  writeFileSync(file, partsRewritten(readFileSync(file), (d) => [d.slides[1]?.part].filter((x) => x !== undefined), lower));
  expect((await ao("open", file)).text).toContain("changed on disk since the folder was laid out");
  const third = (): string => readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => l.endsWith(": groundhog earthenware")) ?? "";
  expect(third()).toMatch(PAST);
  edit(file, 2, /: Raku by dusk$/u, (l) => l.replace("dusk", "noon"));
  const saved = await ao("save", file);
  expect(saved.text).toContain("1 change written");
  expect(third()).toMatch(PAST);
  const anchor = /^\{([a-z0-9]+)\}/u.exec(third())?.[1] ?? "none";
  expect(saved.text).not.toContain(`{${anchor}}`);
  const { counted, printed } = counts(file);
  expect(counted).toEqual(printed);
});
