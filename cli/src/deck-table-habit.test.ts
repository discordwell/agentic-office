// A table's text size against the deck's habit for tables: a size its own line states is the table's, named by one ⚑
// on its line and none in its cells, and deleting that ⚑ puts the size back on runs, end marks and rows together,
// its columns' alignment left alone. A column of figures ao sets right departs from no class.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SMALL = (n: number): string =>
  [
    '# slide · layout "Title and Content"',
    `title: Gourd count ${n}`,
    "content: table",
    "  | Patch | Gourds |",
    "  | Wimble | 14 |",
    "  | Dabwick | 9 |",
    "  | Quorley | 31 |",
  ].join("\n");

const GROWERS = ["Ambry", "Belk", "Cobble", "Dewit", "Esk", "Fallow", "Garth", "Hune", "Imber"];
const BIG = [
  '# slide · layout "Title and Content"',
  "title: Gourd growers by patch",
  "content: table",
  "  | Grower | Patch | Gourds | Share |",
  ...GROWERS.map((g) => `  | ${g} Farm | Low | 1,100 | 10.00% |`),
  "  | Total | | 9,900 | 90.00% |",
].join("\n");

interface Table {
  readonly sizes: readonly string[];
  readonly rows: readonly number[];
  readonly right: number;
}

/** Slide n's table in the file: each size a run or end mark states ("none" for none), rows, cells set right. */
function tableOf(file: string, n: number): Table {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  const xml = /<a:tbl>[\s\S]*<\/a:tbl>/u.exec(read?.ok === true ? read.xml.text : "")?.[0] ?? "";
  const size = (tag: string | undefined): string => /\bsz="(\d+)"/u.exec(tag ?? "")?.[1] ?? "none";
  const runs = [...xml.matchAll(/<a:r>(<a:rPr\b[^>]*>)?/gu)].map((m) => size(m[1]));
  const ends = [...xml.matchAll(/<a:endParaRPr\b[^>]*>/gu)].map((m) => size(m[0]));
  return {
    sizes: [...new Set([...runs, ...ends])].sort(),
    rows: [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1])),
    right: (xml.match(/algn="r"/gu) ?? []).length,
  };
}

/** Slide n's table in the file: whether each figure cell, the second of each row below the header, is set right. */
function figuresRight(file: string, n: number): boolean[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  const rows = (read?.ok === true ? read.xml.text : "").split("</a:tr>").slice(1, -1);
  return rows.map((r) => /algn="r"/u.test(r.split("</a:tc>")[1] ?? ""));
}

/** The lines of slide n's file that hold a ⚑. */
const flagsOn = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => l.includes("⚑"));

const flags = (file: string, find: RegExp): string[] =>
  readdirSync(join(`${file}.ao`, "slides")).flatMap((f) =>
    readFileSync(join(`${file}.ao`, "slides", f), "utf8")
      .split("\n")
      .filter((l) => find.test(l)),
  );

it("names a size set on a table's line once, and puts runs, end marks and rows back together", async () => {
  const file = written("Gourds.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  for (const n of [2, 3, 4])
    writeFileSync(join(`${file}.ao`, "slides", `0${n}-gourds.md`), `${SMALL(n)}\n`);
  await ao("save", file);
  const small = [2, 3, 4].map((n) => ({ right: figuresRight(file, n), flags: flagsOn(file, n) }));
  writeFileSync(join(`${file}.ao`, "slides", "05-growers.md"), `${BIG}\n`);
  await ao("save", file);
  const made = tableOf(file, 5);
  const line = / content · table 11 × 4 · /u;
  edit(file, 5, line, (l) => `${l} · text 14 pt`);
  const sized = await ao("save", file);
  const onLine = flags(file, /⚑ 14 pt\b/u);
  const at14 = tableOf(file, 5);
  const path = slidePath(file, 5);
  writeFileSync(
    path,
    readFileSync(path, "utf8")
      .split("\n")
      .filter((l) => !/⚑ 14 pt\b/u.test(l))
      .join("\n"),
  );
  const back = await ao("save", file);
  const after = tableOf(file, 5);
  expect({
    small,
    sized: { exit: sized.exit, said: /text set to 14 pt/u.test(sized.text) },
    onLine: onLine.length,
    at14: at14.sizes,
    back: { exit: back.exit, notWritten: /Not written/u.test(back.text) },
    sizes: after.sizes.filter((s) => s !== "1800" && s !== "none"),
    rows: after.rows,
    right: after.right,
    flagsLeft: flags(file, /⚑ 14 pt\b/u).length,
  }).toEqual({
    small: [2, 3, 4].map(() => ({ right: [true, true, true], flags: [] })),
    sized: { exit: 0, said: true },
    onLine: 1,
    at14: ["1400"],
    back: { exit: 0, notWritten: false },
    sizes: [],
    rows: made.rows,
    right: made.right,
    flagsLeft: 0,
  });
});
