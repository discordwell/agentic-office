// ao check on a Word file that says its words are in another language than they are in, so that Word marks them all as
// misspelt; and nothing where the two agree, where the words are few or where Word marks none.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const NORWEGIAN = [
  "Møtet ble holdt i fellesrommet, og alle fra styret var til stede.",
  "Styret vedtok at taket på den gamle låven skal legges om etter ferien.",
  "Det er kommet tre tilbud, og det laveste er på 1 240 000 kroner.",
  "Lederen snakker med naboen om støy fra vaskeriet, som har vart i et år.",
];
const DANISH = [
  "Mødet blev holdt i fællesrummet, og alle fra bestyrelsen var til stede.",
  "Bestyrelsen vedtog, at taget på den gamle lade skal lægges om efter ferien.",
  "Der er kommet tre tilbud, og det laveste er på 1.240.000 kroner.",
  "Formanden taler med naboen om støj fra vaskeriet, som har varet i et år.",
];
const ENGLISH = ["The board met in the common room, and all of the members were there.", "It was agreed that the roof of the old barn is to be laid anew after the holidays.", "There are three offers, and the lowest of them is for 1,240,000."];

function file(lines: readonly string[], lang: string): string {
  const name = wordFile("Minutes.docx", lines.map((l) => para(l)).join(""));
  editStyles(name, (xml) => xml.replace(/<w:lang [^>]*\/>/gu, "").replace(/<w:rPrDefault>\s*<w:rPr>/u, `$&${lang}`));
  return name;
}
const tag = (t: string): string => `<w:lang w:val="${t}"/>`;

it("names the language the words are in and where to set it, with the old file and without it", async () => {
  const said = (name: string, to: string): string =>
    `- the text: the file says that its words are English (en-US), and they are ${name}, so Word marks them as misspelt. Set w:lang to the tag of their language, as ${to}, in the document's defaults (w:rPrDefault of the styles) and wherever a style or a run names en-US.`;
  const now = file(NORWEGIAN, tag("en-US"));
  expect(await findings(now)).toEqual([said("Norwegian Bokmål", "nb-NO")]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  expect(await findings(file(DANISH, tag("en-US")))).toEqual([said("Danish", "da-DK")]);
});

it("reads a word that stands in several runs as one", async () => {
  const letters = (t: string): string => `<w:p>${[...t].map((c) => run(c)).join("")}</w:p>`;
  const name = wordFile("Minutes.docx", [...ENGLISH, ...ENGLISH].map(letters).join(""));
  editStyles(name, (xml) => xml.replace(/<w:lang [^>]*\/>/gu, "").replace(/<w:rPrDefault>\s*<w:rPr>/u, `$&${tag("en-GB")}`));
  expect(await findings(name)).toEqual([]);
});

it("says nothing where the words are in the language stated or one next to it, are few, or none is stated or checked", async () => {
  for (const [lines, lang] of [
    [NORWEGIAN, tag("nb-NO")],
    [NORWEGIAN, tag("nn-NO")],
    [NORWEGIAN, tag("da-DK")],
    [ENGLISH, tag("en-GB")],
    [NORWEGIAN.slice(0, 1), tag("en-US")],
    [NORWEGIAN, ""],
    [NORWEGIAN, `<w:noProof/>${tag("en-US")}`],
  ] as const)
    expect(await findings(file(lines, lang))).toEqual([]);
});

it("names British spellings in a file that says American English, and none beside American ones, in names or too few", async () => {
  const words = ["The kerb was mended with two metres of stone, and the neighbours were told.", "The colour of the gate is to be chosen in May."];
  const said = '- the text: the file says that its words are American English (en-US), so Word marks the British spellings in it as misspelt, 4 of them, as "kerb", "metres" and "neighbours". Set w:lang to the tag of their language, as en-GB, in the document\'s defaults (w:rPrDefault of the styles) and wherever a style or a run names en-US.';
  expect(await findings(file(words, tag("en-US")))).toEqual([said]);
  expect(await findings(file(words, tag("en-US")), file(words, tag("en-US")))).toEqual([]);
  expect(await findings(file(words, tag("en-GB")))).toEqual([]);
  expect(await findings(file([...words, "The color of the door stays."], tag("en-US")))).toEqual([]);
  expect(await findings(file(["We met at the Rumour on Enrolment Row, where Rumours was played.", "One kerb was mended."], tag("en-US")))).toEqual([]);
});
