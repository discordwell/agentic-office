// The deck's archive and relationships. The OPC layer is the workbook reader's (xlsx/reader/package.ts), which reads
// any OOXML package on yauzl. One addition: bytes after the end of central directory record, which some decks carry
// and Python's zipfile and LibreOffice accept, are cut before yauzl sees them, since yauzl refuses a comment length
// that does not reach the end of the file.
import { openXlsx, type XlsxPackage } from "../../xlsx/reader/package.ts";
import { ReadError as SheetReadError } from "../../xlsx/reader/xml.ts";
import type { DeckRefusal } from "./model.ts";

export type DeckPackage = XlsxPackage;

export class DeckReadError extends Error {
  readonly reason: DeckRefusal;
  constructor(reason: DeckRefusal, detail: string) {
    super(detail);
    this.reason = reason;
  }
}

const EOCD = 0x06054b50;

/** The archive's length up to its end record and comment, or the whole length when there is no record. */
export function archiveEnd(data: Uint8Array): number {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  for (let i = data.length - 22; i >= Math.max(0, data.length - 22 - 0xffff - 64); i--) {
    if (view.getUint32(i, true) !== EOCD) continue;
    const end = i + 22 + view.getUint16(i + 20, true);
    if (end <= data.length) return end;
  }
  return data.length;
}

export async function openDeck(
  data: Uint8Array,
): Promise<{ readonly pkg: DeckPackage; readonly trailing: number }> {
  const end = archiveEnd(data);
  try {
    return { pkg: await openXlsx(data.subarray(0, end)), trailing: data.length - end };
  } catch (error) {
    throw asDeckError(error);
  }
}

/** The workbook reader's typed errors carry the same reasons for the archive and XML layers. */
export function asDeckError(error: unknown): unknown {
  if (error instanceof SheetReadError) {
    const reason = error.reason === "no_workbook" ? "no_presentation" : error.reason;
    return new DeckReadError(reason, error.message);
  }
  return error;
}
