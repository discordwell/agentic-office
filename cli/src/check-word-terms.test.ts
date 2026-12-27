// ao check on the terms that an agreement defines: one whose definition went while the text goes on using it, one that
// no clause uses any more, and a new one that none uses.
import { afterEach, expect, it } from "vitest";
import { isTold } from "@agentic-office/service/ao/check";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TERMS = ["“Quay” means the stone quay at the end of Oar Street.", "“Quay Day” means a day on which the crane works.", "“Mooring” means the ring and the post given to the Craft."];
const CLAUSES = ["This agreement is between Heron Rowers (the “Boatman”) and Per Strand.", "The Craft lies at the Mooring from April to October.", "The Boatman lifts the Craft out within five Quay Days of the notice.", "Nobody parks on the Quay."];
const agreement = (terms: readonly string[], clauses: readonly string[]): string => wordFile("Berth.docx", [...terms, ...clauses].map((t) => para(t)).join(""));
const said = async (now: string, old = agreement(TERMS, CLAUSES)): Promise<string[]> =>
  (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.includes("definition") || l.includes("defines"));
const without = (k: number): string[] => TERMS.filter((_, n) => n !== k);

it("names a term that is used and defined no more", async () => {
  expect(await said(agreement(without(1), CLAUSES))).toEqual([expect.stringMatching(/^- the text \(".*five Quay Days of the notice\."\): it uses the term "Quay Day"/u)]);
  const [line] = await said(agreement(without(1), CLAUSES));
  expect(line).toContain('it uses the term "Quay Day", whose definition is gone. Put the definition back, or write there what is meant.');
  expect(await said(agreement(["The Craft is a skiff."], CLAUSES), agreement([...TERMS, "“Craft” means the skiff Tern."], CLAUSES))).toEqual([expect.stringContaining('the text goes on using the terms "Quay", "Quay Day", "Mooring" and 1 more, whose definitions are gone. Put the definitions back, or write there what is meant.')]);
  expect(await said(agreement(["“Quay” means the stone quay.", "Quay Day: a day on which the crane works.", ...TERMS.slice(2)], CLAUSES))).toEqual([]);
});

it("names a definition that no clause uses since one was changed, and not one that none used before", async () => {
  const changed = CLAUSES.map((c) => c.replace("five Quay Days", "a week"));
  expect(await said(agreement(TERMS, changed))).toEqual([expect.stringContaining('it defines "Quay Day", and nothing in the text uses that term any more. Take the definition out, or name it in your reply.')]);
  expect(await said(agreement(TERMS, [...changed, "The dues are paid in May."]), agreement(TERMS, changed))).toEqual([]);
  expect(await said(agreement(TERMS, CLAUSES.map((c) => c.replace("Quay Days", "quay days"))))).toEqual([expect.stringContaining('any more, but for "quay day" in small letters.')]);
});

it("names a new definition that nothing uses", async () => {
  const more = "“Winter” means the months from November to March.";
  expect(await said(agreement([...TERMS, more], CLAUSES))).toEqual([expect.stringContaining('it defines "Winter", and nothing in the text uses that term. Write the term where it is meant, or take the definition out.')]);
  expect(await said(agreement([...TERMS, more], [...CLAUSES, "The Craft is ashore in Winter."]))).toEqual([]);
});

it("takes one of several for a use of the term that names them all", async () => {
  const more = (term: string): string => agreement([...TERMS, `“${term}” means the people whom a member brings along.`, "“Lost Parties” means crews that are overdue."], [...CLAUSES, "Each Guest signs the book, and a Lost Party is looked for."]);
  expect(await said(more("Guests"))).toEqual([]);
  expect(await said(more("Helpers"))).toEqual([expect.stringContaining('it defines "Helpers", and nothing in the text uses that term.')]);
});

it("takes definitions that were put into one plain sentence for definitions still", async () => {
  const plain = (words: string): string => agreement([words], CLAUSES);
  expect(await said(plain("In this agreement the Quay is the stone quay at the end of Oar Street, the Mooring is the ring and the post, and the Quay Day is a day on which the crane works."))).toEqual([]);
  expect(await said(plain("In this agreement the Quay is the stone quay at the end of Oar Street, and the Mooring is the ring and the post."))).toEqual([expect.stringContaining('it uses the term "Quay Day", whose definition is gone.')]);
});

it("takes a sentence that says what something includes for no definition of it", async () => {
  const notes = ["Training includes a day afloat.", "Tarring includes the oars.", "Mooring includes the ring and the post.", "Rowers sign for their own Training."];
  expect(await said(agreement([], notes.slice(3)), agreement([], notes))).toEqual([]);
});

it("says nothing of a text that explains a word or two in passing", async () => {
  const notes = (last: string): string => agreement(["Mooring means tying up for good."], ["Mooring is free for the crew.", last]);
  expect(await said(agreement(["Mooring means tying up for good."], ["The crew stays free of dues."]), notes("The crew eats at six."))).toEqual([]);
});

it("leaves out what the reply says of a definition", () => {
  const key = "untrue term unused Quay Day";
  expect(isTold({ key }, "With clause 2 gone, nothing uses the definition of “Quay Day” any more; I left it in.")).toBe(true);
  expect(isTold({ key }, "The Boatman lifts the Craft out within a week now, and not five Quay Days.")).toBe(false);
});
