// ao check on letters that a program read in the wrong encoding, "ZoÃ«" for Zoë, in cells, in a Word file, on a slide
// and on a page; and nothing of good words that come near to that.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { garbledIn } from "@agentic-office/service/ao/check";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HOW = 'Write the letters that were meant, é where "Ã©" stands and ’ where "â€™" does: read the text again in the encoding it was written in (Python: encoding="utf-8", or "cp1252" where "\ufffd" stands).';

async function findings(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
function crew(...names: readonly string[]): string {
  const s = new XSheet("Crew");
  s.cols.push({ min: 1, max: 1, width: 40 });
  s.line(1, 1, [{ v: "Name" }, { v: "Trips" }]);
  names.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 3 }]));
  return bookFile("Crew.xlsx", [s]);
}

it("names them in cells, and not where the old file had them", async () => {
  const wrong = ["ZoÃ« Hill", "Ada West", "Seán’s boat", "RenÃ©e Moss", "Lo\ufffdc Bay"];
  expect(await findings(crew(...wrong))).toEqual([`- sheet "Crew", A2 and A5 to A6: 3 cells show letters read in the wrong encoding: "ZoÃ«", "RenÃ©e", "Lo\ufffdc". ${HOW}`]);
  expect(await findings(crew(...wrong), crew(...wrong.slice(0, 4), "Ada Hill"))).toEqual([expect.stringContaining('sheet "Crew", A6: a cell shows letters read in the wrong encoding: "Lo\ufffdc".')]);
  expect(await findings(crew(...wrong), crew(...wrong))).toEqual([]);
});

it("names them in a Word file and on a slide", async () => {
  const line = `letters read in the wrong encoding stand in the words: "itâ€™s". ${HOW}`;
  const text = (words: string): string => wordFile("Ferry.docx", para(words));
  expect(await findings(text("The ferry runs until itâ€™s dark."), text("The ferry runs until dark."))).toEqual([`- the text: ${line}`]);
  const deck = (words: string): Uint8Array => smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf(words)] }]);
  expect(await checkLines(deck("Until itâ€™s dark"), deck("Until dark"))).toEqual([`- slide 1: ${line}`]);
});

it("holds every model's turn", () => {
  expect(["garbled letters", "markup garbled"].map((key) => isSure({ key, rank: 2 }))).toEqual([true, true]);
});

it("knows the letters of other scripts, and good words from garbled ones", () => {
  for (const wrong of ["SÃ¸ren", "Å»ak", "Â£40", "â‚¬50", "StraÃŸe", "Ð˜Ð²Ð°Ð½", "æ—¥æœ¬", "ï»¿Name", "CÃ”TÃ‰"]) expect(garbledIn(wrong), wrong).toEqual([wrong]);
  for (const good of ["“AMANHÃ”", "«\u00a0café\u00a0»", "«PÂ»", "CORAÇÃO", "»Å»", "é”–", "40 °C ± 3 µm", "à\u00a0– non", "Đà Nẵng", "Größe"]) expect(garbledIn(good), good).toEqual([]);
});
