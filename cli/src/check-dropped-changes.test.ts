// What the drafts of several people hold and the file they were joined into lacks: a change that one of them made alone.
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { droppedChanges } from "./check/dropped-changes.ts";
import { bytesOf } from "./check/kinds.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

let root = "";
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), "ao-dropped-"));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

const RULES = [
  "The orchard is let by the season to one grower.",
  "The grower keeps the ditches clear and the hedges cut.",
  "Bees may stand along the south hedge from April to August.",
  "The gate is locked at dusk, and the key hangs in the porch of the mill.",
  "Dogs stay on the lead.",
  "Fires are lit only in the ring by the pond.",
  "The rent is due on the first of June.",
  "Ladders are kept in the long shed and are lent for a day.",
  "Windfalls belong to whoever picks them up.",
  "Write to the keeper by the end of each month.",
];
type Texts = readonly string[];
const word = (texts: Texts): Uint8Array => bytesOf(wordFile("Rules.docx", texts.map((t) => para(t)).join("")));
/** Two rules a slide, each in a box of its own. */
const deck = (texts: Texts): Uint8Array =>
  smallDeck("Rules", Array.from({ length: Math.ceil(texts.length / 2) }, (_, k) => ({ layout: "Title Only" as const, pieces: [titleOf(`Rules, part ${k + 1}`), ...texts.slice(k * 2, k * 2 + 2).map((t, i) => boxOf(`Rule ${i + 1}`, 2 + 2 * i, t))] })));

/** The rules with each of these put in the place of the one it names by its number, or after it. */
const drafted = (texts: Texts, instead: Readonly<Record<number, string>>, after: Readonly<Record<number, string>> = {}): Texts =>
  texts.flatMap((t, i) => [instead[i] ?? t, ...(after[i] === undefined ? [] : [after[i]])]);

const MAY = { 2: "Bees may stand along the south hedge from March to August.", 4: "Dogs stay on the lead, also in the lane.", 6: "The rent is due on the tenth of June.", 7: "Ladders are kept in the long shed and are lent for a week." };
const JUNE = { 1: "The grower keeps the ditches clear, the hedges cut and the paths mown.", 8: "Windfalls go to the school.", 6: "The rent is due on the last of June." };
const [mays, junes] = [drafted(RULES, MAY), drafted(RULES, JUNE)];
const both = { ...MAY, ...JUNE };

/** What is said of the file with the texts `joined`, where the files `given` lay there. */
function dropped(joined: Texts, given: Readonly<Record<string, Texts>>, of: (texts: Texts) => Uint8Array = word, ext = "docx"): string[] {
  const put = (name: string, texts: Texts): string => {
    const at = join(root, `${name}.${ext}`);
    writeFileSync(at, of(texts));
    return at;
  };
  const kept = new Map(Object.entries(given).map(([name, texts]) => [join("/lent", `${name}.${ext}`), put(name, texts)] as const));
  return droppedChanges(put("Joined", joined), kept, (at) => basename(at)).map((f) => `${f.at}: ${f.seen}. ${f.fix}.`);
}
const DRAFTS = { Rules: RULES, "Rules May": mays, "Rules June": junes };

describe("a file that two drafts of one text were joined into", () => {
  it("is told of a change that one of them made alone and that it lacks", () => {
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), DRAFTS)).toEqual([
      'the text: "Rules May.docx" changes "Dogs stay on the lead." to "Dogs stay on the lead, also in the lane.", which nobody else touched, and the old words stand here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("is told of it by its slide in a deck", () => {
    expect(dropped(drafted(RULES, { ...both, 8: RULES[8] ?? "" }), DRAFTS, deck, "pptx")).toEqual([
      'slide 5 "Rules, part 5": "Rules June.pptx" changes "Windfalls belong to whoever picks them up." to "Windfalls go to the school.", which nobody else touched, and the old words stand here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("is told of a text that one of them put in, by what it follows", () => {
    const more = { ...DRAFTS, "Rules June": drafted(RULES, JUNE, { 5: "Boats are tied to the north post." }) };
    expect(dropped(drafted(RULES, both), more)).toEqual([
      'the text: "Rules June.docx" puts in "Boats are tied to the north post." after "Fires are lit only in the ring by the pond.", and it is not here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("quotes long texts from where they part", () => {
    const long = "The gate is locked at dusk, and the key hangs in the porch of the inn.";
    expect(dropped(drafted(RULES, both), { ...DRAFTS, "Rules May": drafted(mays, { 3: long }) })).toEqual([expect.stringContaining('changes "…porch of the mill." to "…porch of the inn.", which')]);
  });

  it("is told of nothing where it holds all, or lacks only what both changed", () => {
    expect(dropped(drafted(RULES, both), DRAFTS)).toEqual([]);
    expect(dropped(drafted(RULES, { ...both, 6: "The rent is due in June." }), DRAFTS)).toEqual([]);
  });

  it("is told of nothing that a third draft changed too, though little of that one is in it", () => {
    const july = drafted(RULES, { 4: "Dogs stay at home.", 6: "The rent is due in July.", 0: "The orchard is let by the week." });
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), { ...DRAFTS, "Rules July": july })).toEqual([]);
  });
});

describe("no such file", () => {
  it("is one made from the last of three versions, each made from the one before", () => {
    const later = drafted(mays, { 1: JUNE[1], 8: JUNE[8] });
    expect(dropped(drafted(later, { 4: RULES[4] ?? "" }), { Rules: RULES, "Rules May": mays, "Rules June": later })).toEqual([]);
  });

  it("is one made from one draft alone, or without the text they started from", () => {
    expect(dropped(drafted(mays, { 0: "The orchard is let by the year." }), DRAFTS)).toEqual([]);
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), { "Rules May": mays, "Rules June": junes })).toEqual([]);
  });

  it("is one that lay there joined already, and has a change taken out at a later request", () => {
    const joined = drafted(RULES, both);
    expect(dropped(drafted(joined, { 4: RULES[4] ?? "" }), { ...DRAFTS, Joined: joined })).toEqual([]);
  });
});
