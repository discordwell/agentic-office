// A slide whose list comes in bullet by bullet, or whose pieces come in by clicks, takes every edit of its lines: what
// an effect shows shrinks and grows with the bullets under the one that heads it, and a deleted bullet or piece takes
// only what showed it.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const PART = "/ppt/slides/slide2.xml" as PartName;
const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Hedges",
  "content:",
  "  - Cut in March",
  "    - Bring the shears",
  "    - Burn the thorn",
  "  - Water the roots",
  "text box · x 1.00 y 6.20 w 5.00 h 0.50: Ask the farm",
].join("\n");

/** What an effect shows: a shape by words it holds, whole or from one of its paragraphs to another. */
type Shown = readonly [holds: string, st?: number, end?: number];

const node = (id: number, more: string, inner: string): string =>
  `<p:par><p:cTn id="${id}" ${more}fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par>`;

/** The deck with effects on its second slide, each of what it shows; `preset`: with the class PowerPoint gives one. */
async function animated(effects: readonly (readonly Shown[])[], preset = true): Promise<string> {
  const { file } = await newDeck(SLIDE);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, PART) : undefined;
  if (!opened.ok || read?.ok !== true) throw new Error("the slide does not read");
  const xml = read.xml.text;
  const idOf = (words: string): string =>
    /<p:cNvPr id="(\d+)"/u.exec(xml.split("<p:sp>").find((x) => x.includes(words)) ?? "")?.[1] ?? "";
  let id = 3;
  const set = ([holds, st, end]: Shown): string =>
    `<p:set><p:cBhvr><p:cTn id="${id++}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${idOf(holds)}">${st === undefined ? "" : `<p:txEl><p:pRg st="${st}" end="${end}"/></p:txEl>`}</p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
  const each = effects.map((e) => node(id++, preset ? 'presetID="1" presetClass="entr" presetSubtype="0" nodeType="clickEffect" ' : "", e.map(set).join("")));
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${each.join("")}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  const r = replaceParts(opened.doc, [{ part: PART, text: xml.replace("</p:sld>", `${timing}</p:sld>`) }]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const out = written("Hedges.pptx", savePackage(r.doc));
  expect((await ao("open", out)).exit).toBe(0);
  return out;
}

const without = (words: string) => (t: string): string => t.replace(new RegExp(`^ *\\{\\w+\\}[^\\n]*${words}.*\\n`, "mu"), "");
const GROUPS: readonly (readonly Shown[])[] = [[["Cut in March", 0, 2]], [["Cut in March", 3, 3]]];

const DECKS: Readonly<Record<string, () => Promise<string>>> = {
  groups: () => animated(GROUPS),
  bare: () => animated(GROUPS, false),
  both: () => animated([[["Hedges"], ["Ask the farm"]]]),
};

it.each<[string, string, (t: string) => string, string[]]>([
  ["a bullet under another is deleted", "groups", without("Bring the shears"), ["0-1", "2-2"]],
  ["a bullet is put in among those under another", "groups", (t) => t.replace(/^( *\{\w+\} \S+ Bring the shears\n)/mu, "$1    - Oil the pivot\n"), ["0-3", "4-4"]],
  ["a bullet whose effect has no class is deleted", "bare", without("Water the roots"), ["0-2"]],
  ["one of two pieces an effect shows is deleted", "both", without("Ask the farm"), ["whole"]],
])("saves where %s", async (_, kind, edit, left) => {
  const file = (await DECKS[kind]?.()) ?? "";
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  const now = [...slideXml(file, 2).matchAll(/<p:spTgt spid="\d+"(?:\/>|>(?:<p:txEl><p:pRg st="(\d+)" end="(\d+)")?)/gu)];
  expect(now.map((m) => (m[1] === undefined ? "whole" : `${m[1]}-${m[2]}`))).toEqual(left);
});
