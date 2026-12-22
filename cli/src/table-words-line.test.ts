// A line of a table's look words in [ ] alone, directly above new rows or rows made of the document's own lines, is
// that new table's line, as [ … ] ⟦table⟧ is: the save gives the table that look in the save that makes it and says
// what it took, in a new file and in one that has tables, directly and tracked.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Kite day.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

const tables = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
const grid = (xml: string): string[] =>
  [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1] ?? "");
const ROWS = ["| Kite Day | Día de cometas |", "| Bring string. | Lleve hilo. |"];

describe("a line of table words above new rows", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`gives a new file's first table its widths and fixed columns${how}`, async () => {
      const lines = ["[fixed columns · widths 200 pt, 200 pt]", ...ROWS];
      const { file, out } = await savedNew(lines, track);
      expect(out.text).not.toMatch(/Not saved|Not written|paragraph style "fixed columns"/u);
      expect(out.exit).toBe(0);
      const [table] = tables(file);
      expect(table).toMatch(/<w:tblLayout w:type="fixed"\/>/u);
      expect(grid(table ?? "")).toEqual(["4000", "4000"]);
      expect(out.text).toContain(
        "it took from its ⟦table⟧ line: fixed columns · widths 200 pt, 200 pt",
      );
      expect(bodyLines(file)[0]).toMatch(
        /^\{\w{6}\} \[[^\]]*fixed columns · widths 200 pt, 200 pt\] ⟦table · 2 rows × 2 columns/u,
      );
    });
  }

  it("gives no lines and no header row to a table of moved lines above an old one", async () => {
    const { file } = await savedNew(
      ["Kite Day", "Bring string.", "| Day | Field |", "| Monday | North meadow |"],
      false,
    );
    editBody(file, (ls) => {
      const kept = ls.filter((l) => !/Kite Day|Bring string/u.test(l));
      return ["[no lines · no header row]", ...ROWS, "", ...kept];
    });
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|Not written|An empty line/u);
    expect(out.exit).toBe(0);
    const [made, old] = tables(file);
    expect(made).toMatch(/Kite Day/u);
    expect(made).not.toMatch(/w:val="single"/u);
    expect(made).not.toMatch(/<w:tblHeader\/>/u);
    expect(old).toMatch(/Monday/u);
    expect(out.text).toMatch(/it took from its ⟦table⟧ line: no lines · no header row/u);
  });
});

// The rows' height is a word of the table's line there too: read as a paragraph's own, the whole line was refused.
describe("a line of table words with the rows' height above rows", () => {
  const TALL = "[fixed columns · no lines · widths 200 pt · rows 40 mm]";
  const LABELS = ["| Kite Day |", "| Bring string. |"];
  const heights = (xml: string): string[] => xml.match(/<w:trHeight [^>]*>/gu) ?? [];
  const EXACT = '<w:trHeight w:val="2268" w:hRule="exact"/>';

  it.each([
    ["direct", false],
    ["tracked", true],
  ])("sets them in a new file and in one that stands, %s", async (_, track) => {
    const fresh = await savedNew([TALL, ...LABELS], track);
    const old = await savedNew(["Sign the book.", "Ask at the gate."], false);
    editBody(old.file, (ls) => ls.toSpliced(1, 0, TALL, ...LABELS));
    const out = await runAo(["save", old.file, ...(track ? ["--track"] : [])], {});
    for (const { file, said } of [
      { file: fresh.file, said: fresh.out },
      { file: old.file, said: out },
    ]) {
      expect(said.exit, said.text).toBe(0);
      const [made = ""] = tables(file);
      expect(grid(made)).toEqual(["4000"]);
      expect(heights(made)).toEqual([EXACT, EXACT]);
      expect(said.text).toContain(
        "it took from its ⟦table⟧ line: fixed columns · no lines · widths 200 pt · rows 40 mm",
      );
    }
  });

  it("alone, [rows at least 20 mm], sets them", async () => {
    const { file, out } = await savedNew(["[rows at least 20 mm]", ...LABELS], false);
    expect(out.exit, out.text).toBe(0);
    const low = '<w:trHeight w:val="1134" w:hRule="atLeast"/>';
    expect(heights(tables(file)[0] ?? "")).toEqual([low, low]);
  });

  it.each([
    ["a word no table's line takes", ["[no lines · height 24 pt]", ...LABELS], "height 24 pt"],
    ["no row under it", ["[no lines · rows 40 mm]", "Sign the book."], "rows 40 mm"],
    ["words after it", ["[rows 40 mm] Sign the book.", ...LABELS], "rows 40 mm"],
  ])("is refused with %s", async (_, lines, word) => {
    const { out } = await savedNew(lines, false);
    expect(out.exit).toBe(1);
    expect(out.text).toContain(`body.md line 1: [${word}] is not written: write the height of a table's rows as [rows`);
  });
});

const LOOK = "[no lines · widths 200 pt, 200 pt]";
/** `line` made a row of its own words and `beside`, its anchor kept. */
const besideIt = (line: string, beside: string): string =>
  `${line.slice(0, 8)} | ${line.slice(9)} | ${beside} |`;

describe("a line of table words above rows of the document's own lines", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`is the new table's line at the body's first line${how}`, async () => {
      const lines = ["[Title] Tirrow Walks", "Bring a flask.", "- Boots", "- A map", "Sign it."];
      const { file } = await savedNew(lines, false);
      const beside = ["[Title] Marches de Tirrow", "Une gourde.", "- Bottes", "- Une carte"];
      editBody(file, (ls) => [
        LOOK,
        ...ls.slice(0, 4).map((l, i) => besideIt(l, beside[i] ?? "")),
        ...ls.slice(4),
      ]);
      const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(out.text).not.toMatch(/Not saved|Not written|An empty line/u);
      expect(out.exit).toBe(0);
      const [made] = tables(file);
      expect(grid(made ?? "")).toEqual(["4000", "4000"]);
      expect(made).not.toMatch(/w:val="single"/u);
      expect(made).toMatch(/Bottes/u);
      expect(out.text).toContain("it took from its ⟦table⟧ line: no lines · widths 200 pt, 200 pt");
    });
  }

  it("is the new table's line after an old table and an empty line, its widths taken", async () => {
    const old = ["| Day | Start |", "| Monday | Dawn |"];
    const { file } = await savedNew([...old, "", "Sign the book.", "Ask at the gate."], false);
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Sign the book."));
      const beside = ["Signez le livre.", "Demandez à la grille."];
      const rows = ls.slice(at, at + 2).map((l, i) => besideIt(l, beside[i] ?? ""));
      return [...ls.slice(0, at), "", LOOK, ...rows, ...ls.slice(at + 2)];
    });
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|Not written|its columns equal/u);
    expect(out.exit).toBe(0);
    const [first, made] = tables(file);
    expect(first).toMatch(/Monday/u);
    expect(grid(made ?? "")).toEqual(["4000", "4000"]);
    expect(made).not.toMatch(/w:val="single"/u);
    expect(out.text).toContain("it took from its ⟦table⟧ line: no lines · widths 200 pt, 200 pt");
  });

  for (const [had, wrote, xml] of [
    ["centered", "centered", /<w:jc w:val="center"\/>/u],
    ["8 pt before", "8 pt before", /<w:spacing w:before="160"\/>/u],
    ["8 pt before", "12 pt before", /<w:spacing w:before="240"\/>/u],
  ] as const)
    it(`takes a line that shows [${had}] into its cell with [${wrote}]`, async () => {
      const { file } = await savedNew([`[${had}] Sign the book.`, "Ask at the gate."], false);
      editBody(file, (ls) => {
        const at = ls.findIndex((l) => l.includes("Sign the book."));
        const rows = ls
          .slice(at, at + 2)
          .map((l, i) => besideIt(l, ["Signez le livre.", "Demandez à la grille."][i] ?? ""));
        return [...ls.slice(0, at), LOOK, rows[0]?.replace(had, wrote) ?? "", ...rows.slice(1)];
      });
      const out = await runAo(["save", file], {});
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      const [made] = tables(file);
      const [cell] = made?.match(/<w:tc>[\s\S]*?<\/w:tc>/u) ?? [];
      expect(cell).toMatch(/Sign the book\./u);
      expect(cell).toMatch(xml);
    });
});
