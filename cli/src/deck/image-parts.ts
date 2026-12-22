// A deck's image parts as the folder's facts read them, each once a deck, since a master's picture is behind every slide.
import type { OpenDocument } from "@agentic-office/contracts";
import { partBytes } from "@agentic-office/service/core";
import { inkColumns, pixelsOf, type Columns, type MeanColour } from "./ink.ts";
import { jpegMeans } from "./jpeg.ts";

/** An image part's ink by column, read once a deck: a master's picture is drawn behind every slide. */
export function inksOf(doc: OpenDocument): (part: string) => Columns | null {
  const inks = new Map<string, Columns | null>();
  return (part) => {
    if (!inks.has(part)) {
      const b = partBytes(doc, part);
      inks.set(part, b?.ok === true ? inkColumns(b.bytes) : null);
    }
    return inks.get(part) ?? null;
  };
}

/** An image part, a PNG or a JPEG, read once a deck for its mean colours: a master's picture is behind every slide. */
export function pixelsIn(doc: OpenDocument): (part: string) => MeanColour | null {
  const seen = new Map<string, MeanColour | null>();
  return (part) => {
    if (!seen.has(part)) {
      const b = partBytes(doc, part);
      seen.set(part, b?.ok === true ? (pixelsOf(b.bytes) ?? jpegMeans(b.bytes)) : null);
    }
    return seen.get(part) ?? null;
  };
}
