// The words of ao check: each finding with its place, what a person sees and what to write, the worst first.
import type { PackageRefusal } from "@agentic-office/contracts";
import { CIRCLE_FIRST, EXCEL_FILLS, isByHand, type Finding } from "@agentic-office/service/ao/check";
import type { StillFault } from "../still-faults.ts";

export const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);
const rankOf = (n: number): Finding["rank"] => (n <= 1 ? 1 : n === 2 ? 2 : 3);

/** Why ao reads no file that its own program may well open: a form or a size that is ao's own limit, and no fault of the file. */
const OWN_LIMIT = /^(?:strict_presentation|zip64_unsupported|too_large|ratio_exceeded|engine_deadline): /u;
const TWICE = /^duplicate_part_name: two entries are both called (?<names>.+)$/su;
/** How the parts of another file are taken across by the library that hands them over under their old names. */
const ACROSS: Readonly<Record<string, string>> = {
  PowerPoint: ". python-pptx keeps the old name of a part related across from another deck: add a picture anew by `slide.part.get_or_add_image_part(io.BytesIO(part.blob))`, and give a slide a layout of this deck",
  Word: ". python-docx keeps the old name of a part related across from another file: add a picture anew by `document.part.get_or_add_image(io.BytesIO(part.blob))`",
};
/** A file that ao cannot read, with why; whether its own program opens it nobody has seen. One that holds two parts by one
 *  name, as a script leaves it that hands the parts of one file to another, LibreOffice does not open either. */
export function unread(program: string, why: string): Finding {
  const twice = TWICE.exec(why)?.groups?.["names"];
  if (twice !== undefined)
    return { key: "one name twice", at: "the file", seen: `two of its parts are both called ${twice}, so LibreOffice does not open it, and nothing in it was checked`, fix: `Give each part a name of its own${ACROSS[program] ?? ""}`, rank: 0 };
  return {
    key: "not read",
    at: "the file",
    seen: `nothing in it was checked, as ao does not read it: ${why.replace(/^[a-z\d]+(?:_[a-z]+)+: /u, "")}`,
    ...(OWN_LIMIT.test(why) ? { fix: `Open it in ${program} and look yourself`, rank: 1 } : { fix: `Mend that, and open it in ${program} to see that it opens`, rank: 0 }),
  };
}

/** A file that its program cannot read; one that is past a limit of ao's own alone is not read by ao. */
export const unopened = (program: string, why: string): Finding =>
  OWN_LIMIT.test(why) ? unread(program, why) : { key: "does not open", at: "the file", seen: `it does not open as it should in ${program}: ${why}`, fix: "Write it so that it opens there", rank: 0 };

/** A Word file whose text ao cannot read: XML that does not read, as with a prefix that nothing declares, Word does not open. Of all else that ao does not read, nobody has seen what Word does. */
export const unopenedWord = ({ reason, detail }: PackageRefusal): Finding =>
  reason === "xml_malformed" && detail.startsWith("/word/") ? { key: "does not open", at: "the file", seen: `Word does not open this file as it is: ${detail}`, fix: "Mend its XML there", rank: 0 } : unread("Word", `${reason}: ${detail}`);

/** A fault as a save's checks give it, as a finding. */
export const findingOf = (f: StillFault): Finding => ({ key: f.key, at: f.at, seen: f.seen, fix: upper(f.fix), rank: rankOf(f.rank) });

/** What a file is held against where a person, or a program other than ao, saved it while its folder was open. */
export const LATER = "the file as somebody else last saved it";

/** Said once after all that differs from the file as it was: ao cannot know who changed what, as any program may write it. */
export const MAYBE_OTHERS = "Some of this may be somebody else's change: leave that as it is.";

/** Findings said one by one; past this many the rest are counted. */
const SAID = 12;
/** Places a line of like findings names. */
const PLACES = 6;

const LISTED = /(?:"[^"]*"|`[^`]*`)(?:(?:, | and )(?:"[^"]*"|`[^`]*`))*(?: and \d+ more)?/gu;
/** The words that say whether one thing or several are spoken of. */
const ONE_OR_MANY = /\b(?:lies?|is|are|its?|them|their)\b/gu;
/** What makes findings alike: what is seen and what to do, whatever the words and how many, the cells and the sizes. What a
 *  person changed by hand is like nothing else: the words are what is to be put back. */
const alike = (f: Finding): string => isByHand(f) ? f.key : `${f.rank} ${f.seen} ${f.fix}`.replace(LISTED, "").replace(ONE_OR_MANY, "").replace(/\b[A-Z]{1,3}\d*\b|[\d.]+/gu, "");
/** Where a finding stands, less the piece it is on: `slide 3`. */
const placeOf = (f: Finding): string => /^(?:slide|page) \d+/u.exec(f.at)?.[0] ?? f.at;

/** One line for findings that are alike: the first in full, and where the others stand. */
function lineOf(fs: readonly Finding[]): string {
  const [f, ...rest] = fs;
  if (f === undefined) return "";
  const line = `- ${f.at}: ${f.seen}.${f.fix === "" ? "" : ` ${f.fix}.`}`;
  const places = [...new Set(rest.map(placeOf))].filter((p) => p !== "the file");
  const more = places.length - PLACES;
  const where = places.length === 0 ? "" : `: ${places.slice(0, PLACES).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
  return rest.length === 0 ? line : `${line} ${rest.length} more like it${where}.`;
}

/**
 * What a workbook shows in a preview or on a phone alone, after all that a person sees in Excel: its values, then the
 * cells whose font names no typeface, which Excel shows in the workbook's own.
 */
const PREVIEWS = ["no stored values", "faces in a preview"];
const previews = (f: Finding): number => PREVIEWS.indexOf(f.key);

/** A line a finding, the worst first, those alike in one; at most `most` lines, the rest counted. */
export function findingLines(all: readonly Finding[], most: number = SAID): string[] {
  const lines = [...Map.groupBy(all.toSorted((a, b) => a.rank - b.rank || previews(a) - previews(b)), alike).values()].map(lineOf);
  const more = lines.length - most;
  return [...lines.slice(0, most), ...(more > 0 ? [`- and ${more} more, less in the way`] : [])];
}

/** What to do about formulas with no stored value once ao stored those it works out. */
export const byExcel = (f: Finding): Finding => (f.key === "no stored values" && f.fix !== CIRCLE_FIRST ? { ...f, fix: EXCEL_FILLS } : f);

/** Changes of a document said one by one. */
export const LINES = 6;
export const some = (lines: readonly string[]): string[] => [...lines.slice(0, LINES).map((l) => `- ${l}`), ...(lines.length > LINES ? [`- and ${lines.length - LINES} more`] : [])];
