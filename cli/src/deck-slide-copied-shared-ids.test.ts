// Some programs write two shapes of a slide with one id. A copy of such a slide is made: its shapes have an id each,
// and what the slide's connectors and animations name stays the first of the two; the slide it is a copy of is not
// touched.
import { copyFileSync, readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const PART = "/ppt/slides/slide2.xml" as PartName;
const ids = (xml: string): number[] => [...xml.matchAll(/<p:cNvPr id="(\d+)"/gu)].map((m) => Number(m[1]));

/** A deck whose second slide holds three boxes, the last two with the first one's id. */
async function thrice(): Promise<string> {
  const box = (x: number, words: string): string => `text box · x ${x}.00 y 2.00 w 3.00 h 1.00: ${words}`;
  const { file } = await newDeck(
    ['# slide · layout "Title Only"', "title: Medlar jars", box(1, "Jars washed"), box(5, "Lids found"), box(9, "Labels cut")].join("\n"),
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, PART) : undefined;
  if (!opened.ok || read?.ok !== true) throw new Error("the slide does not read");
  const [a = 0, b = 0, c = 0] = ids(read.xml.text).slice(-3);
  const text = read.xml.text.replace(`<p:cNvPr id="${b}"`, `<p:cNvPr id="${a}"`).replace(`<p:cNvPr id="${c}"`, `<p:cNvPr id="${a}"`);
  const r = replaceParts(opened.doc, [{ part: PART, text }]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const out = written("Jars.pptx", savePackage(r.doc));
  expect((await ao("open", out)).exit).toBe(0);
  return out;
}

it("copies a slide whose shapes share an id, each shape of the copy with an id of its own", async () => {
  const file = await thrice();
  const was = slideXml(file, 2);
  expect(new Set(ids(was)).size).toBe(ids(was).length - 2);
  copyFileSync(slidePath(file, 2), slidePath(file, 2).replace(/02-[^/]*$/u, "03a.md"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  const copy = slideXml(file, 3);
  expect(new Set(ids(copy)).size).toBe(ids(copy).length);
  expect(ids(copy)).toHaveLength(ids(was).length);
  for (const words of ["Jars washed", "Lids found", "Labels cut"]) expect(copy).toContain(words);
  expect(slideXml(file, 2)).toBe(was);
  expect(readFileSync(slidePath(file, 3), "utf8")).toContain("Lids found");
});
