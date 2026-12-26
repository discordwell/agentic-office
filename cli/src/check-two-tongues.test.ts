// ao check on a text that stands in two languages, of which a save changed one: the day, the time or the price that the
// other still gives.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>${para("")}`;
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", wordFile("Quay.docx", now), "--against", wordFile("Quay.docx", old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const [TIDE, MAREE] = ["The gate is shut at the top of the tide.", "La porte est fermée à marée haute, et la clé est au bureau."];
it("names the cell that a change in the other language left behind", async () => {
  const rules = (day: string, jour: string): string => table([["English", "Français"], [TIDE, MAREE], [`The slip is closed from ${day} for the tar to dry.`, `La cale est fermée à partir du ${jour} pour le séchage.`], ["The dues are £1,200.50 for the year.", "Les droits sont de 1 200,50 £ pour l’année."]]);
  expect(await said(rules("19 May 2031", "12 mai 2031"), rules("12 May 2031", "12 mai 2031"))).toEqual([
    `- a table's row ("…est fermée à partir du 12 mai 2031 pour le séchage."): the French gives "12 mai 2031" and the English gives "19 May 2031" now, where both gave the same. Write it alike in both languages.`,
  ]);
  expect(await said(rules("19 May 2031", "19 mai 2031"), rules("12 May 2031", "12 mai 2031"))).toEqual([]);
});

it("names the paragraph below, in Welsh or German, and nothing that the two never shared", async () => {
  const [en, cy] = [(t: string): string => para(`The meeting is on 12 June 2031 at ${t} in the net loft.`), (t: string): string => para(`Mae'r cyfarfod ar 12 Mehefin 2031 am ${t} yn y llofft, ac mae te ar gael wedi hynny.`)];
  expect(await said(en("18:30") + cy("19:00"), en("19:00") + cy("19:00"))).toEqual([expect.stringContaining('the Welsh gives "19:00" and the English gives "18:30" now')]);
  const de = para("Die Versammlung ist am 12. Juni 2031 um 19 Uhr auf dem Netzboden, und der Tee ist danach.");
  expect(await said(en("18:30") + de, en("7 pm") + de)).toEqual([expect.stringContaining('the German gives "19 Uhr" and the English gives "18:30" now')]);
  expect(await said(en("18:30") + de, en("20:00") + de)).toEqual([]);
  // The same day in two paragraphs of one language may be of two things.
  const dry = para("The tar is dry on 12 June 2031 at 19:00, and the slip is free.");
  expect(await said(en("18:30") + dry, en("19:00") + dry)).toEqual([]);
});
