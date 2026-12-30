// The tracked changes that a Word file's XML holds, and a save of its folder that tracks what was typed, then accepts or
// rejects every change it made.
import { partOf } from "./word.ts";
import { lines, saved, type WordSaved } from "./word-folder.ts";

type Lines = (lines: string[]) => readonly string[];

/** Every pending change of the lines turned to `choice`: those whose line holds `of` where it is given, "your " for the saver's own. */
export const turned =
  (choice: "accept" | "reject", of = ""): Lines =>
  (lines) =>
    lines.map((l) => (l.includes(of) ? l.replace(/^(\s*↳ (?:your )?)pending\b/u, `$1${choice}`) : l));

const MARK = /<w:((?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change))\b[^>]*>/gu;
/** Every mark of a tracked change in the text, in order: `ins` round words, `¶ ins` on a paragraph's mark, `row ins`, `pPrChange`. */
export const marks = (xml: string): string[] =>
  [...xml.matchAll(MARK)].map((m) => {
    const before = xml.slice(0, m.index);
    const inside = (name: string): boolean => before.lastIndexOf(`<w:${name}>`) > before.lastIndexOf(`</w:${name}>`);
    return `${inside("trPr") ? "row " : inside("pPr") && inside("rPr") ? "¶ " : ""}${m[1] ?? ""}`;
  });

const CUT = /<w:r>((?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?)<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r><w:r>\1<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r>/u;
/** The text with two runs of one look side by side made one, which a rejected change leaves cut in two. */
export function whole(xml: string): string {
  const now = xml.replace(CUT, '<w:r>$1<w:t xml:space="preserve">$2$3</w:t></w:r>');
  return now === xml ? xml : whole(now);
}

export interface Reviewed {
  readonly pending: WordSaved;
  readonly accepted: WordSaved;
  readonly rejected: WordSaved;
}
/** The folder saved with changes tracked, and that file with each of them accepted, and with each rejected. */
export async function reviewed(file: Uint8Array, typed: Parameters<typeof saved>[1]): Promise<Reviewed> {
  const pending = await saved(file, typed, { tracked: true });
  const every = (choice: "accept" | "reject"): Promise<WordSaved> => {
    const edit = turned(choice, "your ");
    return saved(pending.file, { "body.md": edit, "header-footer.md": edit });
  };
  return { pending, accepted: await every("accept"), rejected: await every("reject") };
}
/** The main part of the file, its runs whole. */
export const body = (file: Uint8Array): string => whole(partOf(file));
/** The text's lines without names, the lines of what is pending or said on them, and a table's own line. */
export const words = async (file: Uint8Array): Promise<string[]> => (await lines(file)).filter((l) => !/^\s*↳ |^(?:\[[^\]]*\] )?⟦table/u.test(l));
