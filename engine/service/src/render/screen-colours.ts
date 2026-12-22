// Pictures in print colours (CMYK), a JPEG or a TIFF, turned to screen colours for a drawing. LibreOffice reads their
// inks as plain RGB whatever colour profile they carry: 100% cyan and 55% yellow, teal through a press's profile and
// in PowerPoint, is drawn 00FF73, a lime green, and some of the TIFFs not at all (LibreOffice 24.2). PDFium draws such
// a picture through the profile it carries, so it is drawn once, a pixel a pixel, and the PNG takes its place in the
// copy LibreOffice gets. A picture with no profile does not say which colours its inks are: it is left as it is.
import type { PdfEngine } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  partStamp,
  replaceParts,
  savePackage,
  type PartEdit,
} from "../core/opc/index.ts";
import { pictureAlone, printColours, printedPart, readPicture } from "../core/pdf/pictures/index.ts";

/** A turned picture's long side at most: 300 pixels to the inch over a slide 13.33 in wide, or ao look's widest page. */
const LONGEST = 4000;
/** The share of a conversion's time that turning its pictures may take: LibreOffice has the rest. */
const SHARE = 0.5;

/** Pictures turned before, by what tells their bytes from others' (partStamp): a file is drawn many times in a session. */
export interface TurnedPictures {
  get(stamp: string): Uint8Array | null;
  put(stamp: string, png: Uint8Array): void;
}

/** What `work` gives within `ms`, else null: a render has no end of its own. */
async function within<T>(work: Promise<T>, ms: number): Promise<T | null> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const late = new Promise<null>((done) => {
    timer = setTimeout(done, Math.max(0, ms), null);
  });
  // A worker ended behind the limit fails the work it had: nobody waits for it then.
  work.catch(() => undefined);
  return Promise.race([work, late]).finally(() => clearTimeout(timer));
}

/**
 * A picture file in print colours as a PNG in screen colours (sRGB), by the colour profile it carries and as it is
 * stored; null for one in other colours, with no profile, or not drawn by the deadline.
 */
export async function inScreenColours(b: Uint8Array, engine: PdfEngine, deadlineMs: number): Promise<Uint8Array | null> {
  const from = performance.now();
  if (printColours(b)?.profile !== true) return null;
  const read = readPicture(b);
  const inks = read.ok ? read.pages[0] : undefined;
  if (inks?.space.t !== "cmyk" || inks.space.icc === null) return null;
  const doc = await engine.open(pictureAlone(inks), deadlineMs);
  if ("refused" in doc) return null;
  try {
    const longSidePx = Math.min(LONGEST, Math.max(inks.w, inks.h));
    const drawn = doc.render(0, { longSidePx, clip: null, withForms: false });
    return await within(drawn, deadlineMs - (performance.now() - from));
  } finally {
    doc.close();
  }
}

const PICTURE = /\/media\/[^/]+$/iu;

/**
 * An office file with each picture in print colours that carries a profile in screen colours: a copy, for a drawing.
 * The file's own bytes where it holds none. `engine` is asked for once there is one to turn.
 */
export async function screenCopy(
  bytes: Uint8Array,
  engine: () => PdfEngine,
  deadlineMs: number,
  turned: TurnedPictures | null = null,
): Promise<Uint8Array> {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) return bytes;
  const by = performance.now() + deadlineMs;
  const edits: PartEdit[] = [];
  for (const { name } of packageParts(opened.doc)) {
    if (!PICTURE.test(name) || printedPart(opened.doc, name)?.profile !== true) continue;
    const stamp = partStamp(opened.doc, name);
    const known = stamp === null ? null : (turned?.get(stamp) ?? null);
    const held = known === null ? partBytes(opened.doc, name) : undefined;
    // A picture PDFium fails on is left as it is, as LibreOffice draws it: the rest of the file is drawn all the same.
    const png =
      held?.ok === true
        ? await inScreenColours(held.bytes, engine(), by - performance.now()).catch(() => null)
        : known;
    if (png === null) continue;
    edits.push({ part: name, bytes: png });
    if (known === null && stamp !== null) turned?.put(stamp, png);
  }
  if (edits.length === 0) return bytes;
  const copy = replaceParts(opened.doc, edits);
  return copy.ok ? savePackage(copy.doc) : bytes;
}

/** `converter` given each file with its pictures in screen colours; `engine`: a PDFium of its own, ended after them. */
export function screenConverter(
  converter: OfficeConverter,
  engine: () => PdfEngine & { close(): Promise<void> },
  turned: TurnedPictures | null = null,
): OfficeConverter {
  return {
    async convert(input, target, deadlineMs) {
      const from = performance.now();
      let own: ReturnType<typeof engine> | null = null;
      const bytes = await screenCopy(input.bytes, () => (own ??= engine()), deadlineMs * SHARE, turned).finally(() =>
        own?.close(),
      );
      return converter.convert({ ...input, bytes }, target, deadlineMs - (performance.now() - from));
    },
  };
}
