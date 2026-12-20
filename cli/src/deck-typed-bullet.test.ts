// The bullet the folder writes for a line, `• `, typed at the start of a line that is already in the deck is the
// line's bullet, not its words: a line that drew none is given the bullet and keeps its words, and a line that draws
// another keeps its own and its words, as a new line written so already does. Words that started with it stay.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPara } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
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
} as const;

/** A deck whose one slide's content holds these paragraphs. */
async function opened(paras: readonly GPara[]): Promise<string> {
  const bytes = writePptx({
    title: "Beanpoles",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Bed jobs this week" }] }] },
          },
          {
            kind: "shape",
            name: "Content 2",
            ph: { type: "obj", idx: 1 },
            box: box(0.92, 2.0, 11.5, 4.5),
            body: { paras },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });
  const file = written("Beanpoles.pptx", bytes);
  rmSync(`${file}.ao`, { recursive: true, force: true });
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** Each paragraph of the slide's content in the saved file: its words, and whether it draws its bullet off. */
function paragraphs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const body = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes('idx="1"')) ?? "";
  return [...body.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => {
    const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
    return `${words}${m[0].includes("<a:buNone/>") ? " (no bullet)" : ""}`;
  });
}

const typed = (text: string): GPara => ({ runs: [{ text }], bullet: "none" });

it("gives a line that drew no bullet its bullet where `• ` is typed in place of a typed dash", async () => {
  const file = await opened([
    typed("- Stake the peas"),
    typed("- Net the brassicas"),
    { runs: [{ text: "Lime the far bed" }] },
  ]);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^( {2}\{[a-z0-9]+\}) - /gmu, "$1 • "));
  const s = await ao("save", file);
  expect({ exit: s.exit, typed: s.text.includes('"• ') }).toEqual({ exit: 0, typed: false });
  expect(paragraphs(file)).toEqual(["Stake the peas", "Net the brassicas", "Lime the far bed"]);
  const lines = readFileSync(path, "utf8").split("\n");
  expect(lines.filter((l) => / • (Stake|Net) /u.test(l))).toEqual([
    expect.stringMatching(/^ {2}\{[a-z0-9]+\} • Stake the peas$/u),
    expect.stringMatching(/^ {2}\{[a-z0-9]+\} • Net the brassicas$/u),
  ]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("reads `• ` typed on a line that draws another bullet as that bullet, so nothing changes", async () => {
  const file = await opened([
    { runs: [{ text: "Lime the far bed" }] },
    { runs: [{ text: "Two sacks from the shed" }], level: 2 },
  ]);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^ {4}\{[a-z0-9]+\} ◦ Two sacks from the shed$/mu);
  writeFileSync(path, text.replace(" ◦ Two sacks", " • Two sacks"));
  expect((await ao("save", file)).text).toMatch(/^Nothing to write: .* already holds what each changed line asks/u);
  expect(paragraphs(file)).toEqual(["Lime the far bed", "Two sacks from the shed"]);
});

it("writes new words typed after `• ` on lines that draw another bullet, each keeping its own", async () => {
  const file = await opened([
    { runs: [{ text: "Lime the far bed" }], bullet: { char: "–" } },
    { runs: [{ text: "Two sacks from the shed" }], level: 2 },
  ]);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^ {2}\{[a-z0-9]+\} – Lime the far bed$/mu);
  writeFileSync(
    path,
    text.replace(" – Lime the far bed", " • Lime the far bed by noon").replace(" ◦ Two sacks", " • Three sacks"),
  );
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  expect(paragraphs(file)).toEqual(["Lime the far bed by noon", "Three sacks from the shed"]);
  const lines = readFileSync(path, "utf8").split("\n");
  expect(lines.filter((l) => /sacks|Lime/u.test(l))).toEqual([
    expect.stringMatching(/^ {2}\{[a-z0-9]+\} – Lime the far bed by noon$/u),
    expect.stringMatching(/^ {4}\{[a-z0-9]+\} ◦ Three sacks from the shed$/u),
  ]);
  expect(s.exit).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("keeps `• ` as words on a line whose words started with it", async () => {
  const file = await opened([typed("• Stake the peas"), { runs: [{ text: "Lime the far bed" }] }]);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^ {2}\{[a-z0-9]+\} • Stake the peas$/mu);
  writeFileSync(path, text.replace("• Stake the peas", "• Stake the early peas"));
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  expect(paragraphs(file)).toEqual(["• Stake the early peas (no bullet)", "Lime the far bed"]);
});
