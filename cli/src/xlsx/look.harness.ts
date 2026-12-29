// The pages of a workbook as LibreOffice draws them (SOFFICE or the one on the PATH): those that print and no others.
import { afterEach, expect, test } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { made, rows, withPart, type Rows } from "../../../calls/src/testing/sheets.ts";
import { runAo } from "../cli.ts";
import { dowelBook } from "../testing/dowel-book.ts";
import { removeCopies, written } from "../testing/files.ts";

afterEach(removeCopies);

/** How many pages a look counts, and what it reads on each it drew. */
async function look(file: Uint8Array, ...args: string[]): Promise<{ pages: number; read: string[] }> {
  const soffice = sofficeOf(process.env);
  if (soffice === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  const said = await runAo(["look", written("Book.xlsx", file), ...args], { PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
  expect(said.exit, said.text).toBe(0);
  return { pages: Number(/^(\d+) pages? in all/mu.exec(said.text)?.[1] ?? 0), read: [...said.text.matchAll(/^page \d+: (.*)$/gmu)].map((m) => m[1] ?? "") };
}
const list = (name: string, count: number): Rows => [[name, "Tallies"], ...rows(2, count + 1, (r) => [`${name} ${r}`, r * 3])];

test("a sheet is drawn alone, with no page of another's print area or of the first sheet of a book that opens on none", { timeout: 300_000 }, async () => {
  const alone = await look(made({ Seedlings: list("Seedlings", 90) }));
  expect(alone.pages).toBeGreaterThan(1);
  const area = [{ name: "_xlnm.Print_Area", formula: "Offcuts!$A$1:$B$30", local: 0 }];
  const both = (state: "visible" | "hidden"): Uint8Array =>
    made({ Offcuts: list("Offcuts", 40), Seedlings: list("Seedlings", 90) }, (s) => {
      s.state = state;
    }, area);
  expect(await look(both("hidden"))).toEqual(alone);
  expect(await look(both("visible"), "--sheet", "Seedlings")).toEqual(alone);
  expect(await look(withPart(both("visible"), "/xl/workbook.xml", (x) => x.replace(/<bookViews>.*?<\/bookViews>/su, "")), "--sheet", "Seedlings")).toEqual(alone);
});

test("a page that holds bars of fills or of a colour rule under a heading, and no value, is drawn", { timeout: 300_000 }, async () => {
  const plan = (by: "none" | "fills" | "rule"): Uint8Array =>
    made({ Plan: rows(1, 90, (r) => [`Trellis ${r}`, r % 9, ...rows(3, 11, () => null), r === 1 ? "Week 9" : by === "fills" ? { s: { fill: "5B9BD5" } } : null]) }, (s) => {
      s.cols.push({ min: 1, max: 12, width: 14 });
      if (by === "rule") s.conditional.push({ sqref: "L2:L90", formula: "$B2>=0", dxf: "good" });
    });
  const [none, fills, rule] = [await look(plan("none")), await look(plan("fills")), await look(plan("rule"))];
  expect([fills.pages > none.pages, rule.pages]).toEqual([true, fills.pages]);
});

test("the values stored for a formula that LibreOffice does not know stand on the page", { timeout: 300_000 }, async () => {
  expect((await look(dowelBook())).read).toEqual([expect.stringContaining("over 100 how many spindle 120 spindle 120 cotter 80"), expect.stringContaining("41 82 123 164")]);
});
