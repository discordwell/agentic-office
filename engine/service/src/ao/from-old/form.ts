// What an old file is by its bytes, since a name's ending is no proof: many a .doc is a Rich Text file, many a .xls a
// web page or a list, and some are files of today's form under an old name.
import { compoundFile, isCompoundFile } from "../../core/opc/ole2.ts";
import { workMeter } from "../../core/xml/index.ts";

export type OldForm = "doc" | "xls" | "ppt" | "rtf" | "odt" | "ods" | "odp" | "office" | "locked" | "written" | "other";

const STREAMS: readonly (readonly [string, OldForm])[] = [
  ["WordDocument", "doc"],
  ["Workbook", "xls"],
  ["Book", "xls"],
  ["PowerPoint Document", "ppt"],
];
const ODF: Readonly<Record<string, OldForm>> = { text: "odt", spreadsheet: "ods", presentation: "odp" };
const MIMETYPE = /^PK\u0003\u0004[\s\S]{26}mimetypeapplication\/vnd\.oasis\.opendocument\.([a-z]+)/u;

const LATIN = new TextDecoder("latin1");

/** The file's form; "office" is a package of today's form, "locked" one that needs a password, "written" one of plain letters, as a web page, "other" none of these. */
export function formOf(bytes: Uint8Array): OldForm {
  if (isCompoundFile(bytes)) {
    const file = compoundFile(bytes, workMeter());
    if (file?.names.has("EncryptionInfo") === true) return "locked";
    return STREAMS.find(([name]) => file?.stream(name) !== null)?.[1] ?? "other";
  }
  const head = LATIN.decode(bytes.subarray(0, 128));
  if (head.trim() === "" || head.includes("%PDF-")) return "other";
  if (/^\s*\{\\rtf/u.test(head)) return "rtf";
  if (!head.startsWith("PK\u0003\u0004")) return /[\u0000-\u0008\u000e-\u001f]/u.test(LATIN.decode(bytes.subarray(0, 4096))) ? "other" : "written";
  return ODF[MIMETYPE.exec(head)?.[1] ?? ""] ?? "office";
}
