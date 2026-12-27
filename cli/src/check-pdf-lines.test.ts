// ao check on what a script draws on a PDF's page: lines that run through its own new words, or from a new note
// through the page's, a sum whose minus the font did not have, and other signs that it did not have.
import { deflateSync } from "node:zlib";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** The page with these drawn on it; `chart`: the object that the name /Chart draws. */
const paged = (drawn: readonly string[], chart: readonly string[] = []): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> /XObject << /Chart 6 0 R >> >> >>",
    stream("", [words(72, 100, "Plan of the lower boat house"), ...drawn].join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...chart,
  ]);
const page = (...drawn: readonly string[]): Uint8Array => paged(drawn);
async function findings(...drawn: readonly string[]): Promise<string[]> {
  const args = ["check", written("Boat house, with notes.pdf", page(...drawn)), "--against", written("Boat house.pdf", page())];
  return (await runAo(args, { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}

const NOTE = words(72, 400, "Oil the hinge of the long door");
/** From (90, 300 down the page) to well under the note: through its words. */
const LEADER = "q 1 0 0 RG 90 492 m 160 300 l S Q";

it("names new words that a new line runs through, and none that it stops at, strikes out or is drawn under", async () => {
  expect(await findings(NOTE, LEADER)).toEqual([
    '- page 1: new lines run through the new words "Oil the hinge of the long door". Set each note beside what it speaks of, or lead its line round the words.',
  ]);
  expect(await findings(NOTE, "q 1 0 0 RG 90 492 m 110 410 l S Q")).toEqual([]);
  expect(await findings("q 1 0 0 RG 90 740 m 160 650 l S Q")).toEqual([]);
  expect(await findings(LEADER, "q 1 g 60 380 300 30 re f Q", NOTE)).toEqual([]);
  // The dots of a chart, set as signs, with its line among them.
  expect(await findings(words(72, 400, "\u0095".repeat(30)), LEADER)).toEqual([]);
});

it("names the page's own words that a new note's leader runs through, and none under a line that leads from no note", async () => {
  // The title stands from 72 across and 100 down: its baseline is 692 up the page.
  const box = "q 1 1 0.8 rg 66 376 200 22 re f Q";
  const leader = "q 1 0 0 RG 100 398 m 110 740 l S Q";
  expect(await findings(box, NOTE, leader)).toEqual([
    '- page 1: new lines run through the page\'s own words "Plan of the lower boat house". Set each note beside what it speaks of, or lead its line round the words.',
  ]);
  expect(await findings(box, NOTE, "q 1 0 0 RG 100 398 m 110 680 l S Q")).toEqual([]);
  expect(await findings(box, NOTE, "q 1 0 0 RG 90 740 m 160 650 l S Q")).toEqual([]);
  expect(await findings(box, NOTE, "q 1 0 0 RG 100 398 m 300 420 l 110 740 l S Q")).toEqual([expect.stringContaining("own words")]);
});

it("leaves the upright rule between two narrow columns of a table, and names one through a word", async () => {
  // "Berth" ends 24 to the right of where it starts, and the next column stands 4 behind it.
  const rows = [400, 414, 428].flatMap((down) => [words(72, down, "Berth"), words(100, down, "Boats")]);
  const rule = (x: number): string => `q 0.5 w ${x} 404 m ${x} 352 l S Q`;
  expect(await findings(...rows, rule(98))).toEqual([]);
  expect(await findings(...rows, rule(85))).toEqual([expect.stringContaining("new lines run through the new words")]);
});

it("names a sum that shows a dot for its minus, and no product", async () => {
  expect(await findings(words(72, 400, "5y = 16 \u00b7 6 = 10, not 8"))).toEqual([
    '- page 1: "16 \u00b7 6 = 10" shows "\u00b7" where "\u2212" is meant: the font has no such sign. Write "-" there, or set the words in a font that has the sign, and look for other signs of yours lost so.',
  ]);
  expect(await findings(words(72, 400, "16 \u00b7 6 = 96"))).toEqual([]);
});

it("goes once over a chart of many thousand marks drawn as one packed form", async () => {
  const marks = Array.from({ length: 20_000 }, (_, k) => `${(k % 200) * 3}.${k % 97} ${100 + Math.floor(k / 200) * 2} 1.5 1.5 re f`).join("\n");
  const chart = [stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 612 792] /Filter /FlateDecode", deflateSync(marks).toString("latin1"))];
  const args = ["check", written("Boat house, with notes.pdf", paged(["/Chart Do", NOTE, LEADER], chart)), "--against", written("Boat house.pdf", paged(["/Chart Do"], chart))];
  const { text } = await runAo(args, { PATH: "", AO_LIMIT_S: "45" });
  expect(text).toContain('new lines run through the new words "Oil the hinge of the long door"');
  expect(text).not.toContain("Not checked");
});

it("names signs that the font did not have, which PyMuPDF prints as a dot or a question mark", async () => {
  // As insert_text and insert_textbox write "Zofia Łuczak paid €40 – “at once”" in the font they take by themselves.
  expect(await findings(words(72, 400, "Zofia ·uczak paid ·40 · ·at once· today"))).toEqual([
    expect.stringMatching(/^- page 1: "Zofia ·uczak paid ·40 .*" prints "·" for signs its font has not\. Set it in a font that has them \(PyMuPDF: `insert_htmlbox`, or `fontname` with a `fontfile`\)\.$/u),
  ]);
  expect(await findings(words(72, 400, "Zofia ?uczak paid ?40 ? ?at once? today"))).toEqual([
    expect.stringMatching(/^- page 1: "Zofia \?uczak paid \?40 .*" prints "\?" for signs its font has not\. /u),
  ]);
});

it("says nothing of dots and question marks that are meant", async () => {
  for (const said of ["Oil · paint · rope", "· 40 litres of oil", "Is the long door shut? Ask at 4", "Which oil ? The thin one", "example.org/boats?oil=2", "2 kW·h a day"]) expect(await findings(words(72, 400, said)), said).toEqual([]);
  // A question with the words of its box beside it in smaller letters, and no space between the two in the file.
  expect(await findings(words(72, 400, "Is the long door shut?"), words(175, 400, "yes no", "F 9"))).toEqual([]);
});

it("names words set on a table's or a form's rule, and none over it or struck out", async () => {
  const rule = "q 0.5 w 60 392 m 400 392 l S Q";
  // The rule lies 400 points down the page.
  expect(await findings(rule, words(72, 403, "Oil the hinge of the long door"))).toEqual([
    '- page 1: a line runs through the words "Oil the hinge of the long door". Move the words up or down, clear of the line.',
  ]);
  expect(await findings(rule, words(72, 398, "Oil the hinge of the long door"))).toEqual([]);
  expect(await findings("q 0.5 w 70 392 m 206 392 l S Q", words(72, 403, "Oil the hinge of the long door"))).toEqual([]);
  const alone = async (down: number): Promise<string[]> => (await runAo(["check", written("Boat house.pdf", page(rule, words(72, down, "Oil the hinge of the long door")))], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  expect(await alone(403)).toEqual([expect.stringContaining("a line runs through the words")]);
  expect(await alone(398)).toEqual([]);
});

it("says nothing of words struck out before, where a part of their line went", async () => {
  const rule = "q 0.5 w 60 392 m 400 392 l S Q";
  const file = (name: string, text: string): string => written(name, page(rule, words(72, 403, text)));
  const { text } = await runAo(["check", file("Boat house, short.pdf", "hinge of the long door"), "--against", file("Boat house.pdf", "Oil the hinge of the long door")], { PATH: "" });
  expect(text).not.toContain("a line runs through");
});

it("takes the rule between two cells of a row for no line through their words", async () => {
  const row = [words(72, 400, "Hinge"), words(112, 400, "Oil it in May"), "q 0.4 w 103 380 m 103 404 l S Q"];
  expect(await findings(...row)).toEqual([]);
  expect(await findings(words(72, 400, "Hinge of the door"), "q 0.4 w 103 380 m 103 404 l S Q")).toEqual([expect.stringContaining('the new words "Hinge of the door"')]);
});
