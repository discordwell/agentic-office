// The paragraph styles of a file as a program reads them, gives them another look, makes new ones and puts lines in them.
import { expect, test } from "vitest";
import { read, type Look, type Style } from "../index.ts";
import { changed, decided, linesOf, named, refused } from "../testing/calls.ts";
import { HEADING, para, partOf, run, table, word } from "../testing/word.ts";

const BOATS = "Boats pay by length.";
const FILE = word(
  para(run("Harbour rules"), { props: HEADING }) + para(run(BOATS)) + para(run("The gate shuts at nine.")) + para(run("Lamps are lit at dusk.")) + table([["Berth", "Fee"]]),
);

async function stylesIn(file: Uint8Array): Promise<Map<string, Style>> {
  const r = await read(file);
  if (!r.ok || r.format !== "word") throw new Error("no Word file");
  return new Map(r.facts.styles.map((s) => [s.style, s]));
}
const lookIn = async (file: Uint8Array, style: string): Promise<Look | undefined> => (await stylesIn(file)).get(style)?.look;

test("read says which styles the paragraphs have, how they look and which line has which", async () => {
  const styles = await stylesIn(FILE);
  expect([...styles.values()].map((s) => [s.style, s.paragraphs, s.basedOn])).toEqual([["Normal", 5, null], ["Heading 1", 1, "Normal"]]);
  expect(styles.get("Heading 1")?.look).toMatchObject({ bold: true, keepWithNext: true, align: "left", border: { sides: "none" }, fill: null });
  expect((await linesOf(FILE)).map((l) => l.style)).toEqual(["Heading 1", "Normal", "Normal", "Normal", null, null]);
});

test("a style's look changes in what is given alone, and the answer names it and the styles that follow", async () => {
  const [was, body] = [await lookIn(FILE, "Heading 1"), await lookIn(FILE, "Normal")];
  const r = await changed(FILE, [{ style: "Heading 1", look: { ...was, size: 21, color: "AA3300" } }], { tracked: true });
  expect(await lookIn(r.file, "Heading 1")).toEqual({ ...was, size: 21, color: "AA3300" });
  expect(await lookIn(r.file, "Normal")).toEqual(body);
  expect(partOf(r.file)).toBe(partOf(FILE));
  expect(r.changes).toHaveLength(1);
  expect(r.changes[0]).toMatchObject({ id: "style:Heading 1", kind: "style", line: null, was: "Heading 1", now: "Heading 1", edit: 0 });
  expect(r.changes[0]?.what).toMatch(/^size \S+ → 21 · colour \S+ → AA3300$/u);
  expect(r.notes.map((n) => n.code)).toEqual(["not_tracked"]);
  const all = await changed(FILE, [{ style: "Normal", look: { left: 18, border: { sides: "left", color: "00AA00" }, fill: "EEEEEE" } }]);
  expect(await lookIn(all.file, "Normal")).toMatchObject({ left: 18, border: { sides: "left", color: "00AA00" }, fill: "EEEEEE" });
  expect(all.changes.map((c) => [c.now, c.edit, c.followed])).toEqual([["Normal", 0, undefined], ["Heading 1", undefined, true]]);
});

test("a new style looks like the one it is based on but for what is given, and the same call's edits may use it", async () => {
  const boats = await named(FILE, BOATS);
  const gate = await named(FILE, "The gate shuts at nine.");
  const r = await changed(FILE, [
    { line: gate, text: "[Side note] The gate shuts at ten." },
    { newStyle: "Side note", like: "Normal", look: { italic: true, left: 36 } },
    { lines: [boats], style: "Side note" },
  ]);
  expect(await lookIn(r.file, "Side note")).toEqual({ ...(await lookIn(FILE, "Normal")), italic: true, left: 36 });
  expect((await linesOf(r.file)).map((l) => l.style)).toEqual(["Heading 1", "Side note", "Side note", "Normal", null, null]);
  expect(r.changes.map((c) => [c.kind, c.edit, c.what])).toEqual([
    ["format", 2, "style Normal → Side note"],
    ["text", 0, "style Normal → Side note"],
    ["style", 1, "based on Normal · italic off → on · left indent 0 → 36"],
  ]);
  expect(r.notes).toEqual([]);
});

test("another style for lines is a tracked change of each, and a rejection gives them their own back", async () => {
  const lines = [await named(FILE, BOATS), await named(FILE, "Lamps are lit at dusk.")];
  const r = await changed(FILE, [{ lines, style: "Heading 1" }], { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.line, c.edit, c.revisions.length])).toEqual(lines.map((l) => ["format", l, 0, 1]));
  const styles = async (file: Uint8Array): Promise<unknown> => (await linesOf(file)).map((l) => l.style);
  expect(await styles(await decided(r.file, "reject"))).toEqual(await styles(FILE));
  expect(await styles(await decided(r.file, "accept"))).toEqual(["Heading 1", "Heading 1", "Normal", "Heading 1", null, null]);
});

test("a line is not told as changed where only the name of its style is left out of its text now", async () => {
  const file = word(["One.", "Two."].map((t) => para(run(t))).join("") + ["Three.", "Four."].map((t) => para(run(t), { props: '<w:pStyle w:val="Quote"/>' })).join(""));
  const r = await changed(file, [{ lines: [await named(file, "One.")], style: "Quote" }]);
  expect(r.changes.map((c) => [c.kind, c.now, c.followed])).toEqual([["format", expect.stringContaining("One."), undefined]]);
});

test("a refusal says which styles there are, and which edit makes one", async () => {
  const row = (await linesOf(FILE)).find((l) => l.text.includes("Berth"))?.line ?? "";
  const cases = [
    [{ style: "Sidenote", look: { size: 9 } }, "style_unknown", "{ newStyle, like }"],
    [{ newStyle: "heading 1", like: "Normal" }, "style_exists", "{ style, look }"],
    [{ lines: [row], style: "Quote" }, "no_paragraph", "a table's row"],
    [{ style: "Normal", look: { size: "big" } }, "look_unread", "`size`"],
  ] as const;
  for (const [edit, code, words] of cases) {
    const r = await refused(FILE, [edit as never]);
    expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[0, code]]);
    expect(r.refused[0]?.said).toContain(words);
  }
});
