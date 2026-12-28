// Room asked for between two items of a list whose style shows none between them, and words after a mark in a cell.
import { expect, test } from "vitest";
import { changed, linesOf, named, texts } from "./testing/calls.ts";
import { para, partOf, run, table, word } from "./testing/word.ts";

const bullet = (text: string, more = ""): string => para(run(text), { props: `<w:pStyle w:val="ListBullet"/>${more}` });
const items = word(para(run("Loft rules")) + bullet("Oars are dried.") + bullet("Sails are aired.") + bullet("Dues are paid.") + para(run("The end.")));
/** The properties of the paragraph that holds these words, without its style. */
const propsOf = (file: Uint8Array, words: string): string =>
  (partOf(file).match(/<w:p[ >].*?<\/w:p>/gsu) ?? []).flatMap((p) => (p.includes(words) ? [/<w:pPr>(.*?)<\/w:pPr>/su.exec(p)?.[1] ?? ""] : []))[0]?.replace(/<w:pStyle [^>]*>/u, "") ?? "";
const given = async (file: Uint8Array, words: string, look: string): Promise<Uint8Array> => {
  const line = (await linesOf(file)).find((l) => l.text.includes(words));
  if (line === undefined) throw new Error(words);
  const text = line.text.replace(/^\[[^\]]*\] /u, "");
  return (await changed(file, [{ line: line.line, text: `${look}${text}` }])).file;
};

test("room after an item shows between it and the next, also as much as its style gives where none shows", async () => {
  // The style gives 8 pt after an item, and shows none between two items.
  const same = await given(items, "Sails", "[8 pt after] ");
  expect(propsOf(same, "Sails")).toBe('<w:spacing w:after="160"/><w:contextualSpacing w:val="0"/>');
  expect((await texts(same))[2]).toBe("[8 pt after] - ⟨•⟩ Sails are aired.");
  // Under its own room no other comes to show: the style's 8 pt after it are none.
  const before = await given(items, "Sails", "[6 pt before] ");
  expect(propsOf(before, "Sails")).toBe('<w:spacing w:before="120" w:after="0"/><w:contextualSpacing w:val="0"/>');
});

test("the room taken off an item again leaves it as it was, and the other side's room stays alone", async () => {
  const same = await given(items, "Sails", "[8 pt after] ");
  expect(propsOf(await given(same, "Sails", ""), "Sails")).toBe("");
  const both = await given(items, "Sails", "[6 pt before · 8 pt after] ");
  expect((await texts(both))[2]).toBe("[6 pt before · 8 pt after] - ⟨•⟩ Sails are aired.");
  expect(propsOf(await given(both, "Sails", "[6 pt before] "), "Sails")).toBe('<w:spacing w:before="120" w:after="0"/><w:contextualSpacing w:val="0"/>');
});

test("room after the last item, which its style shows already, is as formatted as it was", async () => {
  const last = await given(items, "Dues", "[12 pt after] ");
  expect(propsOf(last, "Dues")).toBe('<w:spacing w:after="240"/>');
});

test("two spaces after the mark of an item in a cell make it an item, as in a paragraph", async () => {
  const file = word(para(run("Oars")) + table([["Berths", "Skiff"], ["Tern", "Gig"]]));
  const { file: out } = await changed(file, [
    { line: await named(file, "Oars"), text: "-  Oars" },
    { line: await named(file, "Tern"), text: "| -  Tern | Gig |" },
  ]);
  const lines = await texts(out);
  expect([lines[0], lines.at(-1)]).toEqual(["- ⟨•⟩  Oars", "| - ⟨•⟩  Tern | Gig |"]);
});
