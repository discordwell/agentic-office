// Numbered items written one after another are one list where each number goes on from the one above it (1. 2. 3.,
// a. b., i. ii., 1) 2)), and a typed number that goes on from a list the file has joins that list. Only a number that
// does not go on starts a new list, at that number.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, numId?: number): string =>
  `<w:p>${numId === undefined ? "" : `<w:pPr><w:pStyle w:val="ListNumber"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The w:numId of the paragraph holding `words`. */
const numIdOf = (file: string, words: string): string | null =>
  /<w:numId w:val="(\d+)"/u.exec(
    [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ??
      "",
  )?.[1] ?? null;

/** The first number of list `numId`: its definition's first level's start. */
function startOf(file: string, numId: string | null): string | null {
  const numbering = mainXml(file, "/word/numbering.xml");
  const abstract = new RegExp(
    `<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`,
    "u",
  ).exec(numbering)?.[1];
  const def = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstract}"[\\s\\S]*?</w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  const first = /<w:lvl w:ilvl="0"[\s\S]*?<\/w:lvl>/u.exec(def ?? "")?.[0] ?? "";
  return /<w:start w:val="(\d+)"/u.exec(first)?.[1] ?? null;
}

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

const chain =
  (...edits: ((lines: string[]) => string[])[]) =>
  (lines: string[]): string[] =>
    edits.reduce((ls, e) => e(ls), lines);

it("numbered items written one after another whose numbers go on are one list, in each form", async () => {
  const file = wordFile(
    "Plan.docx",
    ["Steps:", "Parts:", "Stages:", "Rooms:", "End."].map((t) => para(t)).join(""),
  );
  const groups = [
    ["Book the hall.", "Send the notice.", "Lock up."],
    ["Frame", "Wheels"],
    ["Plan", "Build"],
    ["Hall", "Annex"],
  ];
  await saved(
    file,
    chain(
      inserted("Steps:", "1. Book the hall.", "2. Send the notice.", "3. Lock up."),
      inserted("Parts:", "- a. Frame", "- b. Wheels"),
      inserted("Stages:", "- i. Plan", "- ii. Build"),
      inserted("Rooms:", "1) Hall", "2) Annex"),
    ),
  );
  const lists = groups.map((g) => g.map((w) => numIdOf(file, w)));
  expect({
    onePerGroup: lists.map((ids) => ids[0] !== null && ids.every((id) => id === ids[0])),
    apart: new Set(lists.map((ids) => ids[0])).size,
  }).toEqual({ onePerGroup: [true, true, true, true], apart: 4 });
});

it("a number that goes on from a list the file has joins it, and one that does not starts a list at its number", async () => {
  const file = wordFile(
    "Plan.docx",
    [para("Steps:"), para("Book the hall.", 2), para("Send the notice.", 2), para("End.")].join(""),
  );
  await saved(file, inserted("Send the notice.", "3. Lock up.", "5. Pay the deposit."));
  const paid = numIdOf(file, "Pay the deposit.");
  expect({
    joined: numIdOf(file, "Lock up."),
    apart: paid !== "2",
    from: startOf(file, paid),
  }).toEqual({ joined: "2", apart: true, from: "5" });
});
