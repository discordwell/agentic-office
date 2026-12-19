// A table's text size set on its line, as a new table is made or on a table the deck holds: every run of its cells
// and every cell's end mark take the size, the line reads it back, and the rows take the height that size needs, so a
// table that ran past the slide's foot at one size is drawn inside it at a smaller one.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HUTS = ["Alder", "Birch", "Cedar", "Damson", "Elm", "Fir", "Gorse", "Hazel", "Ivy", "Juniper"];
const TABLE = [
  "table · x 0.92 y 1.90 w 11.50 h 3.00 · text 24 pt",
  "  | Hut | Beds | Kettles |",
  ...HUTS.map((h, i) => `  | ${h} | ${4 + i} | ${i % 3} |`),
  "  | Store |  |  |",
  "  | Total | 85 | 9 |",
].join("\n");

async function deckWithTable(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = '# slide · layout "Title Only"\ntitle: Huts on the ridge\n';
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  pieceAdded(file, 2, TABLE);
  return file;
}

interface Drawn {
  /** Each size the cells' runs state, "none" for a run that states none. */
  readonly runs: readonly string[];
  /** Each size the cells' paragraphs' end marks state, "none" for a paragraph with none. */
  readonly ends: readonly string[];
  /** The rows' heights in inches. */
  readonly rows: readonly number[];
}

/** Slide 2's table as the file holds it. */
function tableOf(file: string): Drawn {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = /<a:tbl>[\s\S]*<\/a:tbl>/u.exec(read?.ok === true ? read.xml.text : "")?.[0] ?? "";
  const size = (tag: string | undefined): string => /\bsz="(\d+)"/u.exec(tag ?? "")?.[1] ?? "none";
  const runs = [...xml.matchAll(/<a:r>(<a:rPr\b[^>]*>)?/gu)].map((m) => size(m[1]));
  const paras = [...xml.matchAll(/<a:p>[\s\S]*?<\/a:p>/gu)].map((m) => m[0]);
  const ends = paras.map((p) => size(/<a:endParaRPr\b[^>]*>/u.exec(p)?.[0]));
  const rows = [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1]) / 914_400);
  return { runs: [...new Set(runs)], ends: [...new Set(ends)], rows };
}

const tableLine = (text: string): string =>
  text.split("\n").find((l) => / table 13 × 3 /u.test(l)) ?? "";
/** The foot of a piece line's box, in inches from the slide's top. */
const footOf = (line: string): number => {
  const m = / y (\d+\.\d+) w \d+\.\d+ h (\d+\.\d+)/u.exec(line);
  return Number(m?.[1]) + Number(m?.[2]);
};

it("makes a new table at the size its line gives, and changes a made table's size on its line", async () => {
  const file = await deckWithTable("Ridge huts.pptx");
  const made = await ao("save", file);
  const at24 = tableOf(file);
  const line24 = tableLine(await reread(file, 2));
  edit(file, 2, / table 13 × 3 /u, (l) => l.replace(" · text 24 pt", " · text 12 pt"));
  const changed = await ao("save", file);
  const at12 = tableOf(file);
  const line12 = tableLine(await reread(file, 2));
  expect({
    made: { exit: made.exit, said: /a table of 13 rows added at 24 pt/u.test(made.text) },
    at24: { runs: at24.runs, ends: at24.ends, line: line24.includes(" · text 24 pt") },
    pastFoot: footOf(line24) > 7.5,
    changed: {
      exit: changed.exit,
      said: /text set to 12 pt/u.test(changed.text),
      notWritten: /Not written/u.test(changed.text),
    },
    at12: { runs: at12.runs, ends: at12.ends, line: line12.includes(" · text 12 pt") },
    // The table's rows at both sizes, so that each row being shorter is said of all 13 of them.
    rows: [at24.rows.length, at12.rows.length],
    rowsShorter: at12.rows.every((h, r) => h < (at24.rows[r] ?? 0)),
    insideSlide: footOf(line12) <= 7.5,
    again: (await ao("save", file)).text,
  }).toEqual({
    made: { exit: 0, said: true },
    at24: { runs: ["2400"], ends: ["2400"], line: true },
    pastFoot: true,
    changed: { exit: 0, said: true, notWritten: false },
    at12: { runs: ["1200"], ends: ["1200"], line: true },
    rows: [13, 13],
    rowsShorter: true,
    insideSlide: true,
    again: expect.stringMatching(/Nothing to save/u),
  });
});
