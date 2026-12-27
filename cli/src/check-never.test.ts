// ao check on tests in formulas whose answer is settled before a cell is read: a band asked for after a wider one that
// holds it, an AND that nothing passes, an OR that everything does, 20<D2<30, and one cell asked for two words.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Hires": four hires by boat and fee, with the formulas `more` from E2 down. */
function hires(more: readonly XCell[]): string {
  const s = new XSheet("Hires");
  s.cols.push({ min: 1, max: 5, width: 16 });
  s.line(1, 1, ["Boat", "Slip", "Fee", "Hours", "What it is"].map((v) => ({ v })));
  ["Skiff", "Gig", "Punt", "Gig"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: ["North", "South"][k % 2] ?? "" }, { v: 150 + k * 90 }, { v: 2 + k }]));
  more.forEach((c, k) => s.put(k + 2, 5, c));
  return bookFile("Hires.xlsx", [s]);
}
async function said(...formulas: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", hires(formulas.map((f) => ({ f, v: "low" })))], { PATH: "" });
  return text.split("\n").filter((l) => /never given|whatever|at once/u.test(l));
}

it("names a band that is asked for after a wider one, and none in their order", async () => {
  expect(await said('IF(C2>200,"mid",IF(C2>300,"high","low"))')).toEqual(['- sheet "Hires", E2: `C2>300` is asked for after `C2>200`, which takes all of it: "high" is never given. Ask for the narrower one first.']);
  expect(await said('_xlfn.IFS(C2>=200,"mid",C2>=300,"high",TRUE,"low")')).toEqual([expect.stringContaining('`C2>=300` is asked for after `C2>=200`, which takes all of it: "high" is never given')]);
  expect(await said('IF(C2>300,"high",IF(C2>300,"mid","low"))')).toEqual([expect.stringContaining('`C2>300` is asked for after the same test: "mid" is never given. Put one of the two right, or take it out.')]);
  expect(await said('IF(C2>300,"high",IF(C2>200,"mid","low"))', 'IF(C3>200,"mid",IF(D3>300,"high","low"))', 'IF(C4>200,"mid",IF(C4>=200,"edge","low"))', 'IF(C5="","",IF(C5=0,"none","low"))')).toEqual([]);
});

it("names tests that nothing passes, that everything passes, and two signs in a row", async () => {
  expect(await said('IF(AND(C2<200,C2>300),"far","near")')).toEqual(['- sheet "Hires", E2: `AND(C2<200,C2>300)` is FALSE whatever C2 holds, as nothing passes both tests. Write OR where one of them is enough, or turn the signs round.']);
  expect(await said('IF(OR(A2<>"Gig",A2<>"Punt"),"other","low")')).toEqual(['- sheet "Hires", E2: `OR(A2<>"Gig",A2<>"Punt")` is TRUE whatever A2 holds, as everything passes one test or the other. Write AND where both have to be so.']);
  expect(await said('IF(200<C2<300,"mid","low")')).toEqual(['- sheet "Hires", E2: `200<C2<300` holds the TRUE or FALSE of `200<C2` against 300: the answer is FALSE whatever stands there. Write AND(200<C2,C2<300).']);
  expect(await said('IF(AND(C2>200,C2<300),"mid","low")', 'IF(OR(C3<200,C3>300),"far","near")', 'IF(OR(C4<>"",C4<>0),"filled","low")', 'IF((C5>200)=(D5>3),"both","one")')).toEqual([]);
});

it("names a sum that asks one cell for two words", async () => {
  expect(await said('SUMIFS(C2:C5,A2:A5,"Gig",A2:A5,"Punt")')).toEqual(['- sheet "Hires", E2: SUMIFS asks the cells of A2:A5 for "gig" and for "punt" at once, and none holds both: it comes to 0. Take one for each word and add them up.']);
  expect(await said('SUMIFS(C2:C5,A2:A5,"Gig",B2:B5,"North")', 'SUMIFS(C2:C5,A2:A5,"<>Gig",A2:A5,"<>Punt")', 'SUM(SUMIFS(C2:C5,A2:A5,{"Gig","Punt"}))')).toEqual([]);
});
