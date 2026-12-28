// The receipt's line for each slide a save deleted: its words (its own, its notes' and its comments') that the saved
// deck still holds outside what its slides show, or none (gone-text.ts). Its words are read from the deck as it was
// before the save; a slide written anew in the same save holds its own words, which are no leftover, and so do a kept
// slide's chart and the properties' entry of a kept slide's title.
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  relationshipsOf,
  titleOfSlide,
} from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { goneLine, telling, type Shown } from "../gone-text.ts";
import type { DeckBase } from "@agentic-office/deck/folder";

const RUN =
  /<(?:[\w.-]+:)?t(?:\s[^>]*)?>([^<]*)<\/(?:[\w.-]+:)?t>|<(?:[\w.-]+:)?text>([^<]*)<\/(?:[\w.-]+:)?text>/gu;
const unescaped = (s: string): string =>
  s
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");

/** A slide part, its notes' and its comments'. */
const partsOf = (doc: OpenDocument, slide: PartName): PartName[] => [
  slide,
  ...relationshipsOf(doc, slide).flatMap((r) =>
    r.part !== null && /\/(?:notesSlide|comments|comment)$/u.test(r.type) ? [r.part] : [],
  ),
];

/**
 * What the saved deck `file` shows: its slides' parts and every part they reach (notes, comments, charts, layouts),
 * but another slide's, and its slides' titles as the properties list them. A slide written anew may share a deleted
 * slide's words, and so may a kept slide's title or chart.
 */
function shownIn(file: string): Shown {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = o.ok ? readDeck(o.doc) : null;
  if (!o.ok || deck?.ok !== true) return { parts: new Set(), texts: [] };
  const parts = new Set<string>(deck.model.slides.map((s) => s.part));
  const todo: PartName[] = deck.model.slides.map((s) => s.part);
  for (let part = todo.pop(); part !== undefined; part = todo.pop())
    for (const r of relationshipsOf(o.doc, part)) {
      if (r.part === null || parts.has(r.part) || r.type.endsWith("/slide")) continue;
      parts.add(r.part);
      todo.push(r.part);
    }
  return { parts, texts: deck.model.slides.map(titleOfSlide) };
}

/** The words of a slide part, its notes' and its comments'. */
function wordsOf(doc: OpenDocument, slide: PartName): string[] {
  return partsOf(doc, slide).flatMap((part) => {
    const x = partXml(doc, part);
    if (x?.ok !== true) return [];
    return [...x.xml.text.matchAll(RUN)].map((m) => unescaped(m[1] ?? m[2] ?? ""));
  });
}

/** One line per slide the save deleted: `before` is the deck's bytes before it, `file` the saved deck. */
export function goneSlides(
  before: Uint8Array,
  file: string,
  base: DeckBase,
  deleted: ReadonlySet<string>,
): string[] {
  const o = openPackage(before, DEFAULT_LIMITS, ["presentation"]);
  const deck = o.ok ? readDeck(o.doc) : null;
  if (!o.ok || deck?.ok !== true) return [];
  const doc = o.doc;
  const slides = deck.model.slides;
  const gone = base.slides.filter((s) => deleted.has(s.anchor));
  const kept = new Set(
    slides.flatMap((s, i) =>
      gone.some((g) => g.number === i + 1) ? [] : wordsOf(doc, s.part).map((w) => w.trim()),
    ),
  );
  const shown = shownIn(file);
  return gone.flatMap((g) => {
    const slide = slides[g.number - 1];
    if (slide === undefined) return [];
    const texts = telling(wordsOf(doc, slide.part), kept);
    return [goneLine(`the deleted slide ${g.number}`, file, texts, shown)];
  });
}
