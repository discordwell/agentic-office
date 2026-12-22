// What each slide's drawing shows (picture-shows.ts): the slide's number, its part and every part it draws from, its
// layout, master, theme, pictures and charts, and what the presentation says of all slides. Other slides and speaker
// notes are not in a slide's drawing.
import { createHash } from "node:crypto";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  partBytes,
  relationshipsOf,
} from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";

const NOT_DRAWN = /\/(?:slide|notesSlide|notesMaster|handoutMaster)$/u;
const SLIDES = /<((?:\w+:)?sldIdLst)\b[\s\S]*?<\/\1>/u;

const bytesOf = (doc: OpenDocument, part: PartName): Uint8Array => {
  const read = partBytes(doc, part);
  return read?.ok === true ? read.bytes : new Uint8Array(0);
};
const digest = (data: string | Uint8Array): string => createHash("sha256").update(data).digest("hex");

/** The slide's part and each its drawing takes something from. */
function drawnFrom(doc: OpenDocument, slide: PartName): PartName[] {
  const seen = new Set<PartName>([slide]);
  for (const part of seen)
    for (const r of relationshipsOf(doc, part))
      if (r.part !== null && !NOT_DRAWN.test(r.type)) seen.add(r.part);
  return [...seen].sort();
}

/** Of each slide, in the deck's order: what the presentation says of all slides, and what its own parts hold. */
function slidesDrawn(bytes: Uint8Array): { readonly all: string; readonly own: string }[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || read?.ok !== true) return [];
  const { doc } = opened;
  const main = Buffer.from(bytesOf(doc, mainDocumentPart(doc))).toString("utf8").replace(SLIDES, "");
  const known = new Map<PartName, string>();
  const of = (part: PartName): string => {
    const had = known.get(part) ?? digest(bytesOf(doc, part));
    known.set(part, had);
    return had;
  };
  return read.model.slides.map((s) => ({
    all: digest(main),
    own: drawnFrom(doc, s.part).map((part) => `${part} ${of(part)}`).join("\n"),
  }));
}

/** What a drawing of each slide shows, in the deck's order; none for a file that does not read. */
export const slidesShow = (bytes: Uint8Array): string[] =>
  slidesDrawn(bytes).map(({ all, own }, i) => [i + 1, all, own].join("\n"));

/** The slides of `now`, by their index, that hold what they held in `opened`, wherever they stand. */
export function slidesAsOpened(opened: Uint8Array, now: Uint8Array): Set<number> {
  const was = new Set(slidesDrawn(opened).map((s) => s.own));
  return new Set(slidesDrawn(now).flatMap(({ own }, i) => (was.has(own) ? [i] : [])));
}
