// A new row typed under a table's header row is a body row: it copies the nearest body row, not the header, whether the
// header repeats or only looks like one; in a table that has no body row yet it takes the header's borders and widths
// but not its shading, bold or repeating.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { aoMade, SAVES } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The saved row holding `words`, as markup. */
const rowOf = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/gu)].map((m) => m[0]).find((r) => r.includes(words)) ?? "";
/** What a row's cells show: each one's fill or "", and "bold" where its words are. */
const looks = (row: string): string[] =>
  [...row.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map(({ 0: c }) =>
    [/<w:shd [^>]*w:fill="(\w+)"/u.exec(c)?.[1] ?? "", /<w:b\/>/u.test(c) ? "bold" : ""].join(" ").trim(),
  );

/** `line` typed under the line that holds `words`, and the file saved with `flags`. */
async function typedUnder(file: string, words: string, lines: readonly string[], flags: readonly string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.startsWith("{") && l.includes(words) ? [l, ...lines] : [l])));
  const saved = await runAo(["save", ...flags, file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

const HEAD = "| [shaded D9D9D9] **Short** | [shaded D9D9D9] **Meaning** |";
const listed = (...rows: string[]): Promise<string> =>
  aoMade("Short forms.docx", ["# Short forms", "[Table Grid · header row] ⟦table⟧", HEAD, ...rows]);

const BORDERS = '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:space="0" w:color="444444"/></w:tcBorders>';
interface CellLook {
  readonly fill?: string;
  readonly rPr?: string;
  readonly borders?: string;
}
const cell = (words: string, width: number, look: CellLook): string => {
  const shd = look.fill === undefined ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${look.fill}"/>`;
  const rPr = look.rPr === undefined ? "" : `<w:rPr>${look.rPr}</w:rPr>`;
  return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${look.borders ?? ""}${shd}</w:tcPr><w:p><w:pPr>${rPr}</w:pPr><w:r>${rPr}<w:t>${words}</w:t></w:r></w:p></w:tc>`;
};
const row = (a: string, b: string, look: CellLook, second: CellLook = look, trPr = ""): string =>
  `<w:tr>${trPr}${cell(a, 1800, look)}${cell(b, 5200, second)}</w:tr>`;
const table = (...rows: string[]): string =>
  `<w:p><w:r><w:t>Short forms</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="7000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="5200"/></w:tblGrid>${rows.join("")}</w:tbl><w:p/>`;
const REPEATS = "<w:trPr><w:tblHeader/></w:trPr>";

describe.each(SAVES)("a row typed under a header row, $how", ({ flags }) => {
  it("is like the body rows below it", async () => {
    const file = await listed("| BQ | Blue quill |", "| ZR | Zinc rail |");
    await typedUnder(file, "Meaning", ["| AK | Amber kite |", "| AL | Alder lathe |"], flags);
    for (const words of ["Amber kite", "Alder lathe"]) {
      expect(looks(rowOf(file, words))).toEqual(["", ""]);
      expect(rowOf(file, words)).not.toContain("<w:tblHeader/>");
    }
    expect(looks(rowOf(file, "Meaning"))).toEqual(["D9D9D9 bold", "D9D9D9 bold"]);
    const line = (await reopenedLines(file)).find((l) => l.includes("Amber kite")) ?? "";
    expect(line).toMatch(/^\{\w{6}\} \| AK \| Amber kite \|/u);
  });

  it("takes what the body rows carry: a bold first column", async () => {
    const bold = { rPr: "<w:b/>" };
    const file = wordFile(
      "forms.docx",
      table(row("Short", "Meaning", { fill: "D9D9D9", rPr: "<w:b/>" }, undefined, REPEATS), row("BQ", "Blue quill", bold, {})),
    );
    await typedUnder(file, "Meaning", ["| AK | Amber kite |"], flags);
    expect(looks(rowOf(file, "Amber kite"))).toEqual(["bold", ""]);
  });

  it.each([
    { header: "shaded", look: { fill: "1F3864", rPr: '<w:color w:val="FFFFFF"/>' } },
    { header: "bold", look: { rPr: "<w:b/>" } },
  ])("is like the body rows where the first row is $header and does not repeat", async ({ look }) => {
    const file = wordFile("forms.docx", table(row("Short", "Meaning", look), row("BQ", "Blue quill", {})));
    await typedUnder(file, "Meaning", ["| AK | Amber kite |"], flags);
    const made = rowOf(file, "Amber kite");
    expect(looks(made)).toEqual(["", ""]);
    expect(made).not.toContain("FFFFFF");
  });

  it("takes the header's borders and widths, not its shading, bold or repeating, where the table has no body row", async () => {
    const look = { fill: "1F3864", rPr: '<w:b/><w:color w:val="FFFFFF"/>', borders: BORDERS };
    const file = wordFile("forms.docx", table(row("Short", "Meaning", look, look, REPEATS)));
    await typedUnder(file, "Meaning", ["| AK | Amber kite |", "| BQ | **Blue** quill |"], flags);
    const made = rowOf(file, "Amber kite");
    expect(looks(made)).toEqual(["", ""]);
    expect(looks(rowOf(file, "Blue"))).toEqual(["", "bold"]);
    expect(rowOf(file, "Blue")).not.toMatch(/<w:b\/>(?:(?!<\/w:r>).)* quill/u);
    expect(`${made}${rowOf(file, "Blue")}`).not.toMatch(/FFFFFF|<w:tblHeader\/>/u);
    expect(made.split(BORDERS)).toHaveLength(3);
    expect([...made.matchAll(/<w:tcW w:w="(\d+)"/gu)].map((m) => m[1])).toEqual(["1800", "5200"]);
  });
});

it("keeps the look a row typed under a lone header row gives itself", async () => {
  const file = await listed();
  await typedUnder(file, "Meaning", ["| [shaded FFF2CC] **AK** | Amber kite |"], []);
  expect(looks(rowOf(file, "Amber kite"))).toEqual(["FFF2CC bold", ""]);
});

it("keeps a row typed at the end like the row above it, and a row between two body rows likewise", async () => {
  const grey = { fill: "F2F2F2" };
  const file = wordFile(
    "forms.docx",
    table(row("Short", "Meaning", { fill: "D9D9D9" }, undefined, REPEATS), row("BQ", "Blue quill", {}), row("ZR", "Zinc rail", grey)),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("Blue quill") ? [l, "| CT | Clay tile |"] : l.includes("Zinc rail") ? [l, "| AK | Amber kite |"] : [l],
    ),
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(looks(rowOf(file, "Clay tile"))).toEqual(["", ""]);
  expect(looks(rowOf(file, "Amber kite"))).toEqual(["F2F2F2", "F2F2F2"]);
});
