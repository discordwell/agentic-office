// A deck's foot as the footer and slide number tests set and read it: deck.md's lines, and each slide's footer and
// number read from the saved file itself.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { ao } from "./deck-folder.ts";
import { written } from "./files.ts";

/** A new deck of a cover and `slides`, each a slide's file, saved. */
export async function deckOf(name: string, slides: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  slides.forEach((text, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 2}.md`), text));
  const saved = await ao("save", file);
  if (saved.exit !== 0) throw new Error(saved.text);
  return file;
}

/** A slide of `layout` with a title and one point. */
export const pointSlide = (title: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\ncontent:\n  • ${title} by dusk\n`;
/** A slide of the layout with no place of its own, with a text box of `words`. */
export const blankSlide = (words: string): string =>
  `# slide · layout "Blank"\ntext box · x 0.60 y 1.00 w 8.00 h 0.60 · text 18 pt: ${words}\n`;

const deckMd = (file: string): string => join(`${file}.ao`, "deck.md");

/** deck.md's line `key:`, its value; null where it has none. */
export const deckLine = (file: string, key: string): string | null =>
  new RegExp(`^${key}: ?(.*)$`, "mu").exec(readFileSync(deckMd(file), "utf8"))?.[1] ?? null;

/** deck.md's line `key:` written as `value`, under the footer's where deck.md has no such line. */
export function deckLineSet(file: string, key: string, value: string): void {
  const text = readFileSync(deckMd(file), "utf8");
  const line = new RegExp(`^${key}:.*$`, "mu");
  writeFileSync(
    deckMd(file),
    line.test(text)
      ? text.replace(line, () => `${key}: ${value}`)
      : text.replace(/^footer:.*$/mu, (l) => `${l}\n${key}: ${value}`),
  );
}

/** What a slide shows at its foot: its footer's words, and "field" for a slidenum field in a place with no own box. */
export interface ShownFoot {
  readonly footer: string | null;
  readonly number: string | null;
}

/** The saved file's deck and its parts' XML. */
export function savedDeck(file: string): { readonly deck: DeckModel; readonly xml: (part: PartName) => string } {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  const read = readDeck(o.doc);
  if (!read.ok) throw new Error(read.refusal.reason);
  const xml = (part: PartName): string => {
    const x = partXml(o.doc, part);
    return x?.ok === true ? x.xml.text : "";
  };
  return { deck: read.model, xml };
}

const placeIn = (xml: string, type: string): string | undefined =>
  xml.split("<p:sp>").find((s) => new RegExp(`<p:ph [^>]*type="${type}"`, "u").test(s));

const numberIn = (sp: string): string => {
  const field = /<a:fld [^>]*type="slidenum"/u.test(sp);
  return `${field ? "field" : "words"}${/<a:off /u.test(sp) ? " in a box of its own" : ""}`;
};

/** Each slide's footer and number in the saved file, in order. */
export function footOf(file: string): ShownFoot[] {
  const { deck, xml } = savedDeck(file);
  return deck.slides.map((s) => {
    const [footer, number] = [placeIn(xml(s.part), "ftr"), placeIn(xml(s.part), "sldNum")];
    return {
      footer:
        footer === undefined ? null : [...footer.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join(""),
      number: number === undefined ? null : numberIn(number),
    };
  });
}

/** The layouts of the saved file that hold a place of the type, by name. */
export const layoutsWith = (file: string, type: "ftr" | "sldNum"): string[] =>
  savedDeck(file).deck.masters.flatMap((m) =>
    m.layouts.filter((l) => l.placeholders.some((p) => p.type === type)).map((l) => l.name),
  );
