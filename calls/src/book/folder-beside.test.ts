// What stands on a sheet's own lines beside its cells: sorts, merges, notes and links.
import { expect, test } from "vitest";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made, rows, type Rows } from "../testing/sheets.ts";

const LIST: Rows = [["Tool", "Days", "Fee", "Sum"], ["Saw", 3, 9, { f: "C2", v: 9 }], ["Drill", 1, 7, { f: "D2+C3", v: 16 }], ["Plane", 12, 7, { f: "D3+C4", v: 23 }], ["Awl", null, 5, { f: "D4+C5", v: 28 }], ["Adze", "lost", 5, { f: "D5+C6", v: 33 }], ["All", { f: "SUM(B2:B6)", v: 16 }, { f: "SUM(C2:C6)", v: 33 }]];
const LOANS = made({ Loans: LIST }, (s) => {
  s.notes.push({ ref: "A3", author: "Ann Teal", text: "borrowed" });
  s.hyperlinks.push({ ref: "A4", display: "Plane", target: "https://example.com/plane" });
});
const typed = (file: Uint8Array, ...lines: string[]): Promise<FolderSaved> => folderSaved(file, { "sheets/Loans.md": (l) => [...l, ...lines] });
const changed = (file: Uint8Array, to: (line: string) => string | null): Promise<FolderSaved> => folderSaved(file, { "sheets/Loans.md": (l) => l.flatMap((x) => to(x) ?? []) });
const column = (r: FolderSaved, col: string, from = 2, to = 6): unknown[] => rows(from, to, (row) => r.held(`${col}${row}`));
/** The notes and links of a sheet, as lines, without the spaces before them. */
const beside = (r: FolderSaved): string[] => r.text("sheets/Loans.md").split("\n").flatMap((l) => (/^\s+(?:note|link) on /u.test(l) ? [l.trim()] : []));

test("a sort moves each row whole, its note and its link with it, and a running sum is worked out for the new order", async () => {
  const r = await typed(LOANS, "sort by Tool");
  expect(r.rows()).toEqual(["1 | Tool | Days | Fee | Sum", "D3:D6: =D2+C3", "2 | Adze | lost | 5 | =C2 → 5", "3 | Awl |  | 5 | → 10", "4 | Drill | 1 | 7 | → 17", "5 | Plane | 12 | 7 | → 24", "6 | Saw | 3 | 9 | → 33", "7 | All | =SUM(B2:B6) → 16 | =SUM(C2:C6) → 33"]);
  expect(beside(r)).toEqual(["note on A4 by Ann Teal: borrowed", "link on A5: https://example.com/plane"]);
});

test("a sort puts numbers before words and empty cells last, turns them about when it goes down, and goes by a second column", async () => {
  expect(column(await typed(LOANS, "sort by Days"), "B")).toEqual([1, 3, 12, "lost", null]);
  expect(column(await typed(LOANS, "sort by Days descending"), "B")).toEqual(["lost", 12, 3, 1, null]);
  expect(column(await typed(LOANS, "sort A2:D6 by Fee, then Tool descending"), "A")).toEqual(["Awl", "Adze", "Plane", "Drill", "Saw"]);
});

test("a list in parts is sorted part by part, and one with a hidden row, a merge, a series or no such column is left as it is", async () => {
  const parts = made({ Loans: [["Tool", "Days"], ["Saw", 3], ["Drill", 1], ["North", { f: "SUM(B2:B3)", v: 4 }], ["Plane", 4], ["Adze", 2], ["South", { f: "SUM(B5:B6)", v: 6 }]] });
  expect(column(await typed(parts, "sort rows 2 to 3 by Tool", "sort rows 5 to 6 by Days"), "A", 2, 7)).toEqual(["Drill", "Saw", "North", "Adze", "Plane", "South"]);
  const plain: Rows = [["Tool", "Days"], ["Saw", 3], ["Drill", 1], ["Awl", 4]];
  const left: readonly (readonly [Uint8Array, string])[] = [[parts, "sort by Tool"], [made({ Loans: plain }, (s) => s.hiddenRows.add(3)), "sort by Tool"], [made({ Loans: [...plain, [null, 9]] }, (s) => s.merges.push("A4:A5")), "sort by Days"], [LOANS, "sort by Colour"]];
  for (const [file, line] of left) {
    const r = await typed(file, line);
    expect([r.not.length, r.held("A2")]).toEqual([1, "Saw"]);
  }
});

test("cells are merged by a line where only the first holds something, and a title goes across them", async () => {
  const r = await typed(LOANS, "merge A9:C9", "A9: Notes");
  expect([r.text("sheets/Loans.md").includes("\n# merged: A9:C9\n"), r.held("A9")]).toEqual([true, "Notes"]);
  const lost = await typed(LOANS, "merge A2:B2");
  expect([lost.not.length, lost.held("B2"), lost.model.sheets[0]?.merges.length]).toEqual([1, 3, 0]);
  const under = await typed(r.file, "B9: more");
  expect([under.not.length, under.held("A9"), under.held("B9")]).toEqual([1, "Notes", null]);
});

test("a note is put on a cell under a name, changed and taken off by its line, and others stay as they are", async () => {
  const r = await typed(LOANS, "note on C2 by Bea Lin: paid twice", "  note on B2: who?");
  expect(beside(r)).toEqual(["note on C2 by Bea Lin: paid twice", "note on B2 by Ann Teal: who?", "note on A3 by Ann Teal: borrowed", "link on A4: https://example.com/plane"]);
  const next = await changed(r.file, (l) => (l.includes("borrowed") ? null : l.replace("paid twice", "paid once")));
  expect(beside(next)).toEqual(["note on C2 by Bea Lin: paid once", "note on B2 by Ann Teal: who?", "link on A4: https://example.com/plane"]);
});

test("a link is typed as [words](address) or on a line of its own, takes another address, and goes with its look", async () => {
  const r = await typed(LOANS, "F2: [Fee list](https://example.com/b)", "F3: [here](#Loans!A1)", "F4: '[x](https://example.com/x)", "F5: [bad](nothing)", "F6: [one](https://example.com/1) [two](https://example.com/2)", "link on C3: https://example.com/fee");
  expect(["F2", "F3", "F4", "F5", "F6"].map(r.held)).toEqual(["Fee list", "here", "[x](https://example.com/x)", "[bad](nothing)", null]);
  expect(beside(r).filter((l) => l.startsWith("link"))).toEqual(["link on F2: https://example.com/b", "link on C3: https://example.com/fee", "link on F3: #Loans!A1", "link on A4: https://example.com/plane"]);
  expect([r.lines("format.md"), r.not.length]).toEqual([["## Loans", "F2:F3: underlined · color 0563C1", "C3: underlined · color 0563C1"], 1]);
  const next = await changed(r.file, (l) => (l.includes("link on F2") ? null : l.replace("com/plane", "com/planer")));
  expect(beside(next).filter((l) => l.startsWith("link"))).toEqual(["link on C3: https://example.com/fee", "link on F3: #Loans!A1", "link on A4: https://example.com/planer"]);
  expect(next.lines("format.md")).toEqual(["## Loans", "C3: underlined · color 0563C1", "F3: underlined · color 0563C1"]);
});
