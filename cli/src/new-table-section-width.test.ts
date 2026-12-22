// A new table is as wide as the text it stands in: that of its own section, not of the document's last one, a section
// the same save makes round it included, and of one column where the section's text runs in several. Like a table that
// fills its own page's text it fills a wider page's; like a narrower one it stays as wide as that.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

/** The text's width between inch margins on A4 upright and on its side, in twentieths of a point. */
const [UPRIGHT, SIDE] = [9026, 13958] as const;
const para = (t: string, inside = ""): string => `<w:p>${inside}<w:r><w:t>${t}</w:t></w:r></w:p>`;
const setup = (w: number, h: number, more = ""): string =>
  `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"${w > h ? ' w:orient="landscape"' : ""}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>${more}</w:sectPr>`;
const upright = (more?: string): string => setup(11906, 16838, more);
const side = (more?: string): string => setup(16838, 11906, more);
const ends = (section: string): string => `<w:p><w:pPr>${section}</w:pPr></w:p>`;

const cell = (t: string, w: number): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`;
/** A table of two columns, each `w` wide, with lines of its own. */
const table = (w: number): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${2 * w}" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="1F4E79"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/><w:gridCol w:w="${w}"/></w:tblGrid><w:tr>${cell("Spanner", w)}${cell("Hook", w)}</w:tr><w:tr>${cell("Mallet", w)}${cell("Top", w)}</w:tr></w:tbl>`;
const NEW = [
  "| Spanner | Who has it | Back by |",
  "| Mallet | The keeper of the week | Friday at nine |",
  "| Barrow | Any member with a key | Sunday |",
];

/** The new table's width in the file saved after `lines` go below the list's line. */
async function widthOf(
  body: string,
  lines: readonly string[] = NEW,
  flags: readonly string[] = [],
): Promise<{ readonly width: number; readonly file: string }> {
  const file = wordFileWithParts("Spanner list.docx", body, []);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes("The list so far") ? [l, ...lines] : [l])));
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Wider than its page");
  const made = mainXml(file)
    .split("<w:tbl>")
    .find((t) => t.includes("Back by"));
  const grid = /<w:tblGrid>(.*?)<\/w:tblGrid>/u.exec(made ?? "")?.[1] ?? "";
  const width = [...grid.matchAll(/w:w="(\d+)"/gu)].reduce((s, m) => s + Number(m[1]), 0);
  return { width, file };
}
/** Within a point: each column's width is rounded. */
const near = (width: number, text: number): void => {
  expect(Math.abs(width - text), `${width} for ${text}`).toBeLessThanOrEqual(20);
};
const LIST = para("The list so far.");
const REST = para("What is left.");

describe("a new table's width", () => {
  for (const flags of [[], ["--track"]])
    it(`is its own section's text's, not the last one's${flags.length === 0 ? "" : ", tracked"}`, async () => {
      near((await widthOf(LIST + ends(upright()) + REST + side(), NEW, flags)).width, UPRIGHT);
      near((await widthOf(LIST + ends(side()) + REST + upright(), NEW, flags)).width, SIDE);
    });

  it("is the last section's text's as its page is now, where a pending change turned it", async () => {
    const was = `<w:sectPrChange w:id="7" w:author="Wren Tully" w:date="2026-03-02T09:00:00Z">${upright()}</w:sectPrChange>`;
    near((await widthOf(LIST + side(was))).width, SIDE);
  });

  const round = [
    "[A4 portrait · margins 72 pt] ⟦section break · next page⟧",
    ...NEW,
    "[A4 landscape · margins 72 pt] ⟦section break · next page⟧",
  ];
  it("is that of the section the same save makes round it", async () => {
    near((await widthOf(LIST + REST + upright(), round)).width, SIDE);
  });

  it("fills a wider page as the table it is like fills its own, and stays as narrow as a narrow one", async () => {
    near((await widthOf(table(4513) + LIST + REST + upright(), round)).width, SIDE);
    near((await widthOf(table(2400) + LIST + REST + upright(), round)).width, 4800);
  });

  it("is one column's where its section's text runs in several, the narrowest where they differ", async () => {
    const even = '<w:cols w:num="2" w:space="708"/>';
    near((await widthOf(LIST + ends(upright(even)) + REST + upright())).width, (UPRIGHT - 708) / 2);
    const own =
      '<w:cols w:num="2" w:space="526" w:equalWidth="0"><w:col w:w="5000" w:space="526"/><w:col w:w="3500"/></w:cols>';
    near((await widthOf(LIST + ends(upright(own)) + REST + upright())).width, 3500);
  });
});

it("a new table is kept on one page by the height of its own section's page", async () => {
  // Four rows of 130 points stand on A4 upright, and not on its side.
  const rows = [NEW[0] ?? "", ...[1, 2, 3, 4].map((k) => `[height 130 pt] | Barrow ${k} | A key | Friday |`)];
  const kept = async (own: string, last: string): Promise<boolean> => {
    const { file } = await widthOf(LIST + ends(own) + REST + last, rows);
    return bodyLines(file).some((l) => l.includes("kept on one page") && l.includes("⟦table"));
  };
  expect(await kept(upright(), side())).toBe(true);
  expect(await kept(side(), upright())).toBe(false);
});
