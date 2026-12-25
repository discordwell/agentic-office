// A deck's image parts as the folder's facts read them, each once a deck, since a master's picture is behind every slide.
import type { OpenDocument } from "@agentic-office/contracts";
import { partBytes } from "@agentic-office/service/core";
import { oncePerPicture } from "@agentic-office/service/core/pml";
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

/** What was asked of a picture's mean colours, by the region: a deck as it was and as it is hold the same pictures, with
 *  the same words over them, and each finder asks anew. */
interface Asked {
  /** Whether the picture can be read; null before anything tried. */
  isRead: boolean | null;
  readonly means: Map<string, ReturnType<MeanColour>>;
}
const askedOf = oncePerPicture((): Asked => ({ isRead: null, means: new Map() }));

function meansOf(bytes: Uint8Array): MeanColour | null {
  const asked = askedOf(bytes);
  let pixels: MeanColour | null | undefined;
  const read = (): MeanColour | null => (pixels ??= pixelsOf(bytes) ?? jpegMeans(bytes));
  asked.isRead ??= read() !== null;
  if (!asked.isRead) return null;
  return (r) => {
    const region = `${r.x0} ${r.x1} ${r.y0} ${r.y1}`;
    const known = asked.means.get(region);
    if (known !== undefined) return known;
    const mean = read()?.(r) ?? null;
    asked.means.set(region, mean);
    return mean;
  };
}

/** An image part, a PNG or a JPEG, for its mean colours; read once a deck, where they are not known yet. */
export function pixelsIn(doc: OpenDocument): (part: string) => MeanColour | null {
  const seen = new Map<string, MeanColour | null>();
  return (part) => {
    if (!seen.has(part)) {
      const b = partBytes(doc, part);
      seen.set(part, b?.ok === true ? meansOf(b.bytes) : null);
    }
    return seen.get(part) ?? null;
  };
}
