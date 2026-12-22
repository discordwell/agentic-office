// A piece whose words are drawn at several sizes, a heading over smaller lines, shows the smallest and the largest on
// its line, those its words take from their place among them. A new size keeps the heading the larger, a range sets
// both ends, `text N–N pt` gives every word one size, and an overflow's advice names sizes a save takes as they are.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914400;
type Run = readonly [words: string, pt: number | null];

const para = (...runs: readonly Run[]): string =>
  `<a:p>${runs.map(([w, pt]) => `<a:r><a:rPr lang="en-US"${pt === null ? "" : ` sz="${pt * 100}"`}/><a:t>${w}</a:t></a:r>`).join("")}</a:p>`;

/** Slide 1 of a generated deck with this shape too. */
const shapeOn = (shape: string): Uint8Array =>
  partsRewritten(
    generatedDeck("briefing.6"),
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) => xml.replace("</p:spTree>", `${shape}</p:spTree>`),
  );

/** Slide 1 with one text box of these paragraphs. */
const boxOn = (...paras: readonly string[]): Uint8Array =>
  shapeOn(
    `<p:sp><p:nvSpPr><p:cNvPr id="971" name="desk note"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4 * EMU}"/><a:ext cx="${5 * EMU}" cy="${2.5 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras.join("")}</p:txBody></p:sp>`,
  );

const LINE = /^\{[a-z0-9]+\} text box · x 1\.00 y 4\.00 /u;
const boxLine = (file: string): string =>
  readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .find((l) => LINE.test(l)) ?? "";
const sizeShown = (file: string): string => / · (text [^·]*? pt)\b/u.exec(boxLine(file))?.[1] ?? "none";

/** Each run of the box with its size in the file: "Stamp desk 21". */
function runs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
  const xml = read?.ok === true ? (read.xml.text.split('name="desk note"')[1] ?? "") : "";
  return [...xml.matchAll(/<a:r>.*?<a:t>([^<]*)<\/a:t><\/a:r>/gu)].map(
    (m) => `${m[1] ?? ""} ${/ sz="(\d+)"/u.exec(m[0])?.[1] ?? "none"}`,
  );
}

async function sized(file: string, size: string): Promise<{ exit: number; text: string }> {
  edit(file, 1, LINE, (l) => l.replace(/ · text [^·]*? pt\b/u, ` · ${size}`));
  return ao("save", file);
}

const HEADED = [
  para(["Stamp desk", 24]),
  para(["Bring the card and the parcel slip", 18]),
  para(["Ask for the green form", 18]),
];

it("keeps a heading larger than the lines under it when the piece takes one new size, and says the sizes", async () => {
  const file = written("parcel desk.pptx", boxOn(...HEADED));
  expect((await ao("open", file)).exit).toBe(0);
  expect(sizeShown(file)).toBe("text 18–24 pt");
  const saved = await sized(file, "text 16 pt");
  expect(saved.text).toMatch(/\{\w+\} text 18–24 pt → 16–21 pt, .*`text 16–16 pt` gives all its words one size/u);
  expect({ exit: saved.exit, shown: sizeShown(file), runs: runs(file) }).toEqual({
    exit: 0,
    shown: "text 16–21 pt",
    runs: ["Stamp desk 2100", "Bring the card and the parcel slip 1600", "Ask for the green form 1600"],
  });
});

it("sets the smallest and the largest size of a range, and one size for all where both ends are one", async () => {
  const file = written("parcel desk.pptx", boxOn(...HEADED));
  expect((await ao("open", file)).exit).toBe(0);
  const range = await sized(file, "text 14-20 pt");
  expect(range.text).toMatch(/\{\w+\} text 18–24 pt → 14–20 pt$/mu);
  expect(runs(file)).toEqual([
    "Stamp desk 2000",
    "Bring the card and the parcel slip 1400",
    "Ask for the green form 1400",
  ]);
  const one = await sized(file, "text 15–15 pt");
  expect(one.text).toMatch(/text 14–20 pt → 15 pt, one size for all its words$/mu);
  expect({ shown: sizeShown(file), runs: runs(file) }).toEqual({
    shown: "text 15 pt",
    runs: ["Stamp desk 1500", "Bring the card and the parcel slip 1500", "Ask for the green form 1500"],
  });
});

it("counts the size words take from their place, and the sizes within one line", async () => {
  // A text box's words that state no size are drawn at 18 pt.
  const file = written("parcel desk.pptx", boxOn(para(["42", 40], [" of 60 parcels came back dry", null])));
  expect((await ao("open", file)).exit).toBe(0);
  expect(sizeShown(file)).toBe("text 18–40 pt");
  await sized(file, "text 14 pt");
  expect(runs(file)).toEqual(["42 3100", " of 60 parcels came back dry 1400"]);
});

it("says how to give all the words one size when most of them have the size typed", async () => {
  const file = written("parcel desk.pptx", boxOn(...HEADED));
  expect((await ao("open", file)).exit).toBe(0);
  const saved = await sized(file, "text 18 pt");
  expect(saved.exit).toBe(1);
  expect(saved.text).toMatch(/it stays text 18–24 pt, as most of its words are 18 pt already: write `text 18–18 pt`/u);
  expect(runs(file)[0]).toBe("Stamp desk 2400");
});

const TABLE = / table \d+ × 2 /u;
const cell = (words: string, pt: number): string =>
  `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para([words, pt])}</a:txBody><a:tcPr/></a:tc>`;
const row = (pt: number, ...cells: readonly string[]): string =>
  `<a:tr h="370840">${cells.map((c) => cell(c, pt)).join("")}</a:tr>`;
/** A table of two columns from `y` inches down, its header at 16 pt over rows at 12 pt. */
const grid = (y: number, ...rows: readonly string[]): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="971" name="desk note"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${EMU}" y="${y * EMU}"/><a:ext cx="${4 * EMU}" cy="${(rows.length + 1) * 370840}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="${2 * EMU}"/><a:gridCol w="${2 * EMU}"/></a:tblGrid>${row(16, "Shelf", "Parcels")}${rows.join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

it("keeps a table's header larger than its rows when the table takes one new size or a range", async () => {
  const file = written("parcel desk.pptx", shapeOn(grid(4, row(12, "Upper", "14"), row(12, "Lower", "31"))));
  expect((await ao("open", file)).exit).toBe(0);
  const set = async (size: string): Promise<string> => {
    edit(file, 1, TABLE, (l) => l.replace(/ · text [^·]*? pt\b/u, ` · ${size}`));
    return (await ao("save", file)).text;
  };
  expect(await set("text 18 pt")).toMatch(/\{\w+\} text 12–16 pt → 18–24 pt, /u);
  expect(runs(file)).toEqual(["Shelf 2400", "Parcels 2400", "Upper 1800", "14 1800", "Lower 1800", "31 1800"]);
  expect(await set("text 14–15 pt")).toMatch(/\{\w+\} text 18–24 pt → 14–15 pt$/mu);
  expect(runs(file)).toEqual(["Shelf 1500", "Parcels 1500", "Upper 1400", "14 1400", "Lower 1400", "31 1400"]);
  expect(await set("text 14–14 pt")).toMatch(/text 14–15 pt → 14 pt, one size for all its words$/mu);
  expect(new Set(runs(file).map((r) => r.split(" ").at(-1)))).toEqual(new Set(["1400"]));
});

it("names a range for a table of two sizes past the slide's foot, and it is inside at it", async () => {
  const rows = Array.from({ length: 9 }, (_, k) => row(14, `Bay ${k + 1}`, `${7 * (k + 1)}`));
  const file = written("parcel desk.pptx", shapeOn(grid(4, ...rows)));
  expect((await ao("open", file)).exit).toBe(0);
  const flag = /⚑ the table's foot runs .* past the slide's foot, .*: write `(text (\d+)–(\d+) pt)` for `text 14–16 pt`/u;
  const named = flag.exec(readFileSync(slidePath(file, 1), "utf8"));
  expect(Number(named?.[2])).toBeLessThan(Number(named?.[3]));
  edit(file, 1, TABLE, (l) => l.replace("text 14–16 pt", named?.[1] ?? ""));
  expect((await ao("save", file)).exit).toBe(0);
  const now = readFileSync(slidePath(file, 1), "utf8");
  expect(now).toContain(` · ${named?.[1] ?? "none"} · `);
  expect(now).not.toMatch(/the table's foot runs/u);
});

const DESKS = ["Stamp desk", "Map room", "Night rack", "Repair bench"];

it("names a range for an overflowing body of several sizes, and its words fit at it", async () => {
  const file = written("parcel desk.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const items = DESKS.flatMap((d) => [`  • ${d}`, "    • open until the last parcel is in", "    • closed on fair days"]);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Parcels and shelves", "content:", ...items, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const flag = /⚑ overflows by .*add `· (text (\d+)–(\d+) pt)` to the end/u.exec(readFileSync(path, "utf8"));
  expect(Number(flag?.[2])).toBeLessThan(Number(flag?.[3]));
  edit(file, 2, / content · /u, (l) => `${l} · ${flag?.[1] ?? ""}`);
  expect((await ao("save", file)).exit).toBe(0);
  const now = readFileSync(slidePath(file, 2), "utf8");
  expect(now).toMatch(new RegExp(` content · .* · fits, .* · ${flag?.[1] ?? "none"}\\b`, "u"));
  expect(now).not.toMatch(/overflow/u);
});
