// The receipt's line for each slide a save deleted: its words (its own, its notes' and its comments') that the saved
// deck still holds in any part but its slides' own, or none (gone-text.ts). Its words are read from the deck as it was
// before the save; a slide written anew in the same save holds its own words, which are no leftover.
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  relationshipsOf,
} from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { goneLine, telling } from "../gone-text.ts";
import type { DeckBase } from "./folder.ts";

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

/** The parts of every slide of the saved deck `file`: its slides' words, which a slide written anew may share. */
function slidesParts(file: string): Set<string> {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = o.ok ? readDeck(o.doc) : null;
  if (!o.ok || deck?.ok !== true) return new Set();
  return new Set(deck.model.slides.flatMap((s) => partsOf(o.doc, s.part)));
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
  const own = slidesParts(file);
  return gone.flatMap((g) => {
    const slide = slides[g.number - 1];
    if (slide === undefined) return [];
    const texts = telling(wordsOf(doc, slide.part), kept);
    return [goneLine(`the deleted slide ${g.number}`, file, texts, own)];
  });
}
