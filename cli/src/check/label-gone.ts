// A file's sensitivity label, which says in Word, Excel and PowerPoint who may have it, gone with the part that holds it:
// openpyxl leaves it out of a workbook as it saves, LibreOffice of a Word file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Finding } from "@agentic-office/service/ao/check";
import { packagePart, partXml, relationshipsOf } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import type { FileKind } from "./parts.ts";

/** The program that leaves a label's own part out as it saves a file of the kind; none is known to of a deck. */
const LEAVES: Readonly<Partial<Record<FileKind, string>>> = { workbook: "openpyxl", docx: "LibreOffice" };

const PROPERTIES = "/docProps/custom.xml" as PartName;

/** The part that holds a label not taken off, or null: in a part of its own, or, as older programs wrote it, in the file's properties. */
function labelledIn(doc: OpenDocument): PartName | null {
  const text = (part: PartName): string => {
    const x = packagePart(doc, part) === undefined ? null : partXml(doc, part);
    return x?.ok === true ? x.xml.text : "";
  };
  const own = relationshipsOf(doc, null).find((r) => r.type.endsWith("/classificationlabels"))?.part ?? null;
  if (own !== null && [...text(own).matchAll(/<(?:\w+:)?label\s[^>]*>/gu)].some(([l]) => /\benabled="(?:1|true)"/u.test(l) && !/\bremoved="(?:1|true)"/u.test(l))) return own;
  // openpyxl names the namespace of a value on the value itself.
  return /name="MSIP_Label_[^"]*_Enabled"[^>]*>\s*<(?:\w+:)?\w+(?:\s[^>]*)?>\s*true\s*</iu.test(text(PROPERTIES)) ? PROPERTIES : null;
}

export function labelGone(kind: FileKind, was: OpenDocument | null, now: OpenDocument): Finding[] {
  const part = was === null ? null : labelledIn(was);
  if (part === null || labelledIn(now) !== null) return [];
  const by = part === PROPERTIES ? undefined : LEAVES[kind];
  return [{
    key: "label gone",
    at: "the file",
    seen: `its sensitivity label, which says who may have it, is gone with ${part.slice(1)}`,
    fix: `Put that part back from the file as it was, with its lines in [Content_Types].xml and _rels/.rels, the one there with Id="rIdLabel", as its old Id may be another's now${by === undefined ? "" : `; ${by} leaves it out as it saves, so do this after its last save`}`,
    rank: 2,
  }];
}
