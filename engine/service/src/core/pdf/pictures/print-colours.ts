// Pictures in print colours (CMYK), a JPEG or a TIFF, as a line of the folder names them: a fact of the file, since
// programs show such a picture in other colours than it prints in, or than one another do. Each is read by its header
// alone, and once a process: a command reads a package more than once.
import type { OpenDocument } from "@agentic-office/contracts";
import { packagePart, partBytes, partStamp } from "../../opc/index.ts";
import { tiffHead } from "./ifd.ts";
import { jpegInks, profileFor } from "./jpeg.ts";
import { Unread } from "./types.ts";

/** A picture in print colours; `profile`: a colour profile in it says which colours its inks are. */
export interface PrintColours {
  readonly profile: boolean;
}

const TAG = { photometric: 262, icc: 34675 } as const;
/** PhotometricInterpretation 5, Separated: CMYK but where the file names other inks (TIFF 6.0, section 16). */
const SEPARATED = 5;

function tiffInks(b: Uint8Array): PrintColours | null {
  const head = tiffHead(b);
  if (head === null) return null;
  const ifd = head.read(head.first);
  if (ifd.number(TAG.photometric, -1) !== SEPARATED) return null;
  const icc = ifd.bytes(TAG.icc);
  return { profile: icc !== null && profileFor(icc, 4) !== null };
}

/** A picture file's print colours; null for one in other colours, of another kind, or whose header cannot be read. */
export function printColours(b: Uint8Array): PrintColours | null {
  try {
    return b[0] === 0xff && b[1] === 0xd8 ? jpegInks(b) : tiffInks(b);
  } catch (e) {
    if (e instanceof Unread || e instanceof RangeError) return null;
    throw e;
  }
}

/** What a line says of a picture in print colours. */
export const printWords = (p: PrintColours): string => `print colours (CMYK)${p.profile ? "" : " with no colour profile"}`;

const MAY_BE = /\.(?:jpe?g|jfif|tiff?)$/iu;
const seen = new Map<string, PrintColours | null>();

/** The print colours of a package's picture part. */
export function printedPart(doc: OpenDocument, part: string): PrintColours | null {
  if (packagePart(doc, part) === undefined || !(MAY_BE.test(part) || /jpeg|tiff/u.test(packagePart(doc, part)?.contentType ?? ""))) return null;
  const stamp = partStamp(doc, part);
  const known = stamp === null ? undefined : seen.get(stamp);
  if (known !== undefined) return known;
  const held = partBytes(doc, part);
  const inks = held?.ok === true ? printColours(held.bytes) : null;
  if (stamp !== null) seen.set(stamp, inks);
  return inks;
}
