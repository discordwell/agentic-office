// Words typed over others in a Word file's folder: what look they take, where a line's own look may stand, and how many
// runs they are in the file.
import { expect, test } from "vitest";
import { each } from "../testing/each.ts";
import { para, run } from "../testing/word.ts";
import { cell, file, grid, p, saved, written } from "../testing/word-folder.ts";

const GREY = '<w:color w:val="808080"/>', BLUE = '<w:color w:val="1F3864"/>';
const looked = (text: string, look: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const runsOf = (xml: string): string[] => xml.match(/<w:r>.*?<\/w:r>/gsu) ?? [];
/** The colour of the run that holds each of these words, "" for none of its own. */
const colours = (xml: string, words: readonly string[]): string[] =>
  words.map((w) => { const r = runsOf(xml).find((x) => x.includes(w)); return r === undefined ? "no such run" : (/<w:color w:val="(\w+)"/u.exec(r)?.[1] ?? ""); });

test("an answer of several paragraphs in place of a form's grey guidance has none of its grey, in the text and in cells, tracked too", async () => {
  const said = ["First of it", "Second of it", "Third of it"];
  const ask = p("Why should an orchard stand here, and who will look after it?"), guide = para(looked("Type your answer here.", GREY));
  const boxed = grid("", cell("Aim") + cell("").replace(/<w:p>.*<\/w:p>/u, guide), cell("Site") + cell("").replace(/<w:p>.*<\/w:p>/u, guide));
  // The guidance's words go, and its colour with them, which stands on the line or on the words.
  const typed = (between: string) => (all: string[]): string[] => {
    const at = all.findIndex((l) => l.includes("Type your answer here."));
    const line = (all[at] ?? "").replace(/\[colour 808080\] /u, "").replace(/\[([^\]]*)\]\{colour 808080\}/u, "$1").replace("Type your answer here.", said.map((w) => `${w}.`).join(between));
    return all.toSpliced(at, 1, ...line.split("\n"));
  };
  for (const tracked of [false, true])
    for (const [body, between] of [[file(ask, guide, p("The end.")), "\n"], [file(ask, boxed, p("The end.")), " ¶ "]] as const) {
      const s = await saved(body, typed(between), { tracked });
      expect(colours(s.xml(), said)).toEqual(["", "", ""]);
    }
  // A paragraph that is changed in part keeps its look, and a line typed after it has it.
  const blue = await saved(file(para(looked("We prune the trees each winter.", BLUE)), ask), (l) => l.flatMap((x) => (x.includes("each winter") ? [x.replace("winter", "March"), "Pears come last."] : [x])));
  expect(colours(blue.xml(), ["each", "Pears"])).toEqual(["1F3864", "1F3864"]);
});

test("a look typed after a line's marker is the line's look, and brackets that hold any other word are its words", async () => {
  const notice = file(para(run("Turnos"), { props: '<w:pStyle w:val="Heading1"/>' }), para(run("Cierre la puerta."), { props: '<w:pStyle w:val="ListBullet"/>' }));
  await each([
    ["after the marker", "# [lang es-ES] Turnos", "[lang es-ES] # Turnos"],
    ["beside one before it", "[centered] # [lang es-ES] Turnos", "[lang es-ES · centered] # Turnos"],
    ["words of its own", "# [lang draft] Turnos", "# [lang draft] Turnos"],
  ], async (_, line, stands) => expect((await saved(notice, written(["# Turnos", line]))).lines[0]).toBe(stands));
  expect((await saved(notice, written([/- (⟨•⟩ )?Cierre/u, "- $1[lang es-ES] Cierre"]))).lines[1]).toBe("[lang es-ES] - ⟨•⟩ Cierre la puerta.");
});

test("a sentence written anew in one look is one run; a word in another look and the runs beside it stay, and tracked each change is its own", async () => {
  const [was, now] = ["The groyne is a low wall of stone laid across the beck.", "The groyne means any bank of stone or turf that stands across the beck, less its gate."];
  const words = (xml: string): string[] => runsOf(xml).map((r) => r.replace(/<[^>]+>/gu, ""));
  for (const look of ["<w:b/>", ""]) expect(words((await saved(file(para(looked(was, look))), written([was, now]))).xml())).toEqual([now]);
  const parts = await saved(file(para(run("The ") + looked("groyne", "<w:i/>") + run(" is a low wall. ") + run("Heed the tide."))), written(["is a low wall", "means any low bank"]));
  expect(words(parts.xml())).toEqual(["The ", "groyne", " means any low bank. ", "Heed the tide."]);
  expect(words((await saved(file(p(was)), written([was, now]), { tracked: true })).xml()).length).toBeGreaterThan(3);
});
