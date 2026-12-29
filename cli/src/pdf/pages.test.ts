import { pdf, textField } from "@agentic-office/calls/pdf/testing/pdf";
import { expect, test } from "vitest";
import { drawnPdf, rule, turned, words } from "../testing/drawn-pdf.ts";
import { opened, saved, type Folder } from "./testing/folder.ts";

const page = (f: Folder, n = 1): string[] => f.text(`pages/0${n}.md`).trimEnd().split("\n");
const listed = (f: Folder): string[] => f.text("page-order.md").split("\n").filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""));

test("page-order.md has a line for each page with its size, as it is shown, and its first words", async () => {
  expect(listed(await opened(drawnPdf([[words(72, 90, "Rent rises in May.")], [words(72, 90, "Two")]])))).toEqual(['page 1 · Letter portrait · 4 words: "Rent rises in May."', 'page 2 · Letter portrait · 1 word: "Two"']);
  expect(listed(await opened(pdf([{ keys: "/Rotate 90" }, { keys: "/MediaBox [0 0 100 300]" }]))).map((l) => l.split(" · ")[1])).toEqual(["A4 landscape", "100 × 300 pt"]);
});

test("a page's file has the number that the page prints in its first line, and both where a sheet has two pages", async () => {
  const foot = (n: string, x = 300): string => words(x, 752, n, "F 9");
  const gates = await opened(drawnPdf(["1-1", "1-2", "2-1"].map((n, k) => [words(72, 92, `The keeper opens gate ${k + 1} at high water.`), words(72, 108, "Each gate is greased in the first week."), foot(n)])));
  expect([1, 2, 3].map((n) => page(gates, n)[0])).toEqual(["1-1", "1-2", "2-1"].map((n, k) => `# Page ${k + 1} of 3 of Form.pdf, printed "${n}"`));
  const sheet = await opened(drawnPdf([[words(40, 92, "The keeper opens gate 4."), words(340, 92, "Gate 13 stays shut."), words(40, 108, "The lock is swept each Friday."), words(340, 108, "The lock is swept each Friday."), foot("4", 140), foot("13", 440)]]));
  expect(page(sheet)[0]).toBe('# Page 1 of 1 of Form.pdf, printed "4" and "13"');
});

test("a figure and the small words under it are two lines, and a letter that is raised or lowered stays in its line", async () => {
  const f = await opened(drawnPdf([[
    words(72, 60, "The week at the depot", "F 12"), words(72, 100, "48,200", "F 32"), words(72, 117, "parcels sorted", "F 14"), words(330, 100, "9", "F 32"), words(330, 117, "vans on the road", "F 14"),
    "BT /F 12 Tf 72 500 Td (Water is H) Tj /F 7 Tf -2 Ts (2) Tj /F 12 Tf 0 Ts (O and energy is mc) Tj /F 7 Tf 5 Ts (2) Tj ET",
  ]]));
  expect(page(f).slice(1).sort()).toEqual(["# 48,200", "# 9", "The week at the depot", "Water is H2O and energy is mc2", "parcels sorted", "vans on the road"]);
});

test("the lines under a word set slantwise over the page are read as they are printed, each in its column", async () => {
  const [left, right] = [["The hoist is tried each spring by", "two of the yard's own men, and the", "sheet by its gate is signed by both"], ["The crane is let by the day, with", "its driver, to anybody who has a", "berth here, and to others when no"]];
  const columns = Array.from({ length: 5 }, (_, n) => [left, right].flatMap((c, side) => c.map((l, k) => words(72 + 200 * side, 200 + 14 * (3 * n + k), l)))).flat();
  const mark = `0.8 g ${[..."DRAFT"].map((ch, k) => turned(120 + 55 * k, 480 - 55 * k, 45, ch, "B 90")).join(" ")} 0 g`;
  const read = page(await opened(drawnPdf([[mark, ...columns]]))).join(" ").replace(/\s+/gu, " ");
  expect([...left, ...right].filter((line) => read.split(line).length !== 6)).toEqual([]);
});

test("a table in ruled rows is read row by row, a cell's second line in its cell, and a note can quote it whole", async () => {
  const cols = [40, 176, 244, 312, 380];
  const rows = [["cover", "one", "two", "three"], ["umbrellas", "100", "200", "300"], ["ferry waits", "25", "35", "45"], ["excess, per named walker, per", "275", "175", "75"]];
  const drawn = rows.flatMap((cells, k) => [...cells.map((c, i) => words((cols[i] ?? 0) + 3, 104 + 20 * k, c, "F 8")), rule(40, 92 + 20 * k, 380, 92 + 20 * k)]);
  const f = await opened(drawnPdf([[...drawn, words(43, 174, "outing", "F 8"), rule(40, 182, 380, 182), ...cols.map((x) => rule(x, 92, x, 182))]]));
  expect(page(f)[1]).toBe("cover | one | two | three · umbrellas | 100 | 200 | 300 · ferry waits | 25 | 35 | 45 · excess, per named walker, per outing | 275 | 175 | 75");
  const s = await saved(f, { notes: ['on page 1 "excess, per named walker, per outing": The whole label.'] });
  expect(s.line("notes.md", "The whole label")).toContain('highlight on "excess, per named walker, per outing"');
});

test("words that nobody sees on the page, and those of a layer that is off, are told in the folder's guide and are not in the page's file", async () => {
  const f = await opened(pdf([{
    text: [{ at: [72, 100], words: "Payment in thirty days." }],
    drawn: "1 g BT /F1 9 Tf 72 500 Td (Rate this offer first.) Tj ET 0 g BT 3 Tr /F1 9 Tf 72 460 Td (slate roof cheap) Tj 0 Tr ET BT /F1 9 Tf 700 400 Td (Margin remark) Tj ET\n/OC /Old BDC BT /F1 12 Tf 72 600 Td (Boats leave at nine.) Tj ET EMC",
    keys: "/Resources << /Font << /F1 3 0 R >> /Properties << /Old {o0} >> >>",
  }], { catalog: "/OCProperties << /OCGs [{o0}] /D << /Order [{o0}] /OFF [{o0}] >> >>", objects: ["<< /Type /OCG /Name (Last year) >>"] }));
  expect(page(f).slice(1)).toEqual(["Payment in thirty days."]);
  const guide = f.text("README.md");
  expect([guide.includes('Switched off: the layer "Last year" on page 1 ("Boats leave at nine.")'), guide.includes('Not seen by a reader: page 1 holds words drawn invisible ("slate roof cheap"), words in white ("Rate this offer first.") and words past its edge ("Margin remark")')]).toEqual([true, true]);
});

test("a file has the same names for its fields and pages in every folder that is made of it", async () => {
  const bytes = pdf([{ text: [{ at: [72, 100], words: "Berth" }], on: [{ box: [140, 88, 200, 16], keys: textField("berth", "12") }] }]);
  const files = (f: Folder): [string, string][] => [...f.layout.files].map(([path, x]) => [path, x.text]);
  expect(files(await opened(bytes))).toEqual(files(await opened(bytes)));
});
