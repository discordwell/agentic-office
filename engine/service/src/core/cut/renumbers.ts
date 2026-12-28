// Whether what a cut writes into the whole file can give a line there another number, or a reference other words: an item
// came or went, a caption, a note, or words that a reference shows. All references of a long file are looked at only then.
import type { OpenDocument } from "@agentic-office/contracts";
import { styleNumbering } from "../styles/index.ts";
import { readDocument } from "../wml/index.ts";

/** Markup of the whole file, and what is written in its place. */
interface Rewritten {
  readonly was: string;
  readonly now: string;
}

/** `now`: the small file, of whose styles some may be new to the long one. */
export function renumbers(long: OpenDocument, now: OpenDocument, edits: readonly Rewritten[]): boolean {
  const sheets = [long, now].map((doc) => readDocument(doc).sheet);
  const numbered = (style: string | null): boolean => sheets.some((s) => styleNumbering(s, style ?? s.defaultParagraph) !== null);
  const all = numbered(null);
  /** What of some markup numbers hang on, in its order. */
  const counted = (xml: string): string => {
    const some = [...xml.matchAll(/<w:numPr>.*?<\/w:numPr>|<w:pStyle\b[^>]*?w:val="([^"]*)"|<w:(?:foot|end)noteReference\b|<w:instrText\b[^>]*>[^<]*|<w:fldSimple\b[^>]*>|<w:p[ >]/gsu)].flatMap(
      ([what, style]) => (style === undefined ? (what.startsWith("<w:p") ? (all ? ["p"] : []) : [what]) : numbered(style) ? [style] : []),
    );
    // One that is struck or put in as a tracked change counts otherwise than one that stands.
    return some.length === 0 ? "" : [...some, ...(xml.match(/<w:(?:ins|del|moveFrom|moveTo)\b/gu) ?? [])].join("\n");
  };
  const isNamed = (name: string): boolean => {
    const by = new RegExp(`\\b(?:NOTE)?REF\\s+"?${name.replace(/[\\^$.*+?()[\]{}|/]/gu, "\\$&")}(?![\\p{L}\\p{N}_])`, "iu");
    // Word gives such a name to what a reference is made to, whose field can be written in pieces.
    return name.startsWith("_Ref") || readDocument(long).stories.some((s) => by.test(s.named.t.source));
  };
  const names = (xml: string): string[] => [...xml.matchAll(/<w:bookmarkStart\b[^>]*?w:name="([^"]*)"/gu)].map((m) => m[1] ?? "");
  return edits.some(({ was, now }) => counted(was) !== counted(now)) || [...new Set(edits.flatMap(({ was, now }) => [...names(was), ...names(now)]))].some(isNamed);
}
