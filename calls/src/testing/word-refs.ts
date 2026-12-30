// A Word file whose clauses Word numbers, 1., 1.1 and (a), with live references between them, and figures with captions.
import { laidOut } from "./word-folder.ts";
import { over } from "./over.ts";
import { field, marked, para, partOf, run, word, type Made } from "./word.ts";

const LEVELS = [["Head", "decimal", "%1."], ["Text", "decimal", "%1.%2"], ["Item", "lowerLetter", "(%3)"]] as const;
const NUMBERED =
  LEVELS.map(([id], k) => `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="${k}"/><w:numId w:val="7"/></w:numPr></w:pPr></w:style>`).join("") +
  '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style>';
const LISTS = `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS.map(
  ([id, format, text], k) => `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`,
).join("")}</w:abstractNum>`;

/** A paragraph of these runs in a style. */
export const at = (style: "Head" | "Text" | "Item" | "Caption" | "Normal", runs: string): string => para(runs, { props: `<w:pStyle w:val="${style}"/>` });
/** Words that the bookmark `_Ref<id>` holds. */
export const held = (id: number, words: string): string => marked(`_Ref${id}`, id, run(words));
/** A live reference to it: its number, or with "" as the switch its words. */
export const ref = (id: number, shown: string, how = " \\r"): string => field(`REF _Ref${id}${how} \\h`, shown);
/** The file of these paragraphs with the clauses' numbers. */
export const clauses = (blocks: string, made: Made = {}): Uint8Array =>
  over(word(blocks, { ...made, styles: `${NUMBERED}${made.styles ?? ""}` }), {
    "/word/numbering.xml": (xml) => {
      const to = xml.indexOf("<w:num ") < 0 ? xml.lastIndexOf("</w:numbering>") : xml.indexOf("<w:num ");
      return `${xml.slice(0, to)}${LISTS}${xml.slice(to)}`.replace("</w:numbering>", '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num></w:numbering>');
    },
  });
/**
 * Rules of a pier: 1. Boats (1.1, 1.2), 2. Swimming (2.1), 3. Fishing (3.1 with (a) and (b)), 4. Lights (4.1, 4.2),
 * 5. Fees (5.1), with references to Fishing, Lights and 3.1(b).
 */
export const pierRules = (more = "", made: Made = {}): Uint8Array =>
  clauses(
    at("Head", run("Boats")) +
      at("Text", run("A boat pays as clauses ") + ref(103, "3") + run(" and ") + ref(104, "4") + run(" say.")) +
      at("Text", run("A boat is tied at both ends.")) +
      at("Head", run("Swimming")) +
      at("Text", run("No one swims at night: see clause ") + ref(104, "4") + run(" for the hours.")) +
      at("Head", held(103, "Fishing")) +
      at("Text", run("A rod may be used:")) +
      at("Item", run("from the end; and")) +
      at("Item", held(131, "after six.")) +
      at("Head", held(104, "Lights")) +
      at("Text", run("The lamps are lit at dusk.")) +
      at("Text", run("Rods come in under clause ") + ref(131, "3.1(b)", " \\w") + run(" once they are lit.")) +
      at("Head", held(105, "Fees")) +
      at("Text", run("A fee is due as clause ") + ref(103, "3") + run(" asks.")) +
      more,
    made,
  );
/** The caption "Figure k: words", its number a field and its label and number held by a bookmark. */
export const caption = (k: number, words: string, code = "SEQ Figure \\* ARABIC", shown = `${k}`): string =>
  at("Caption", marked(`_Ref70${k}`, 700 + k, run("Figure ") + field(code, shown)) + run(`: ${words}`));
/** A line that refers to that caption. */
export const seen = (k: number, shown = `${k}`): string => para(run("See ") + ref(Number(`70${k}`), `Figure ${shown}`, "") + run("."));

/** What each reference and each caption's number shows, in order, and where each leads: the pending deletions of `xml` left out. */
export const leads = (file: Uint8Array): string[] =>
  [...partOf(file).replace(/<w:del [^>]*>.*?<\/w:del>/gsu, "").matchAll(/<w:instrText[^>]*> ?REF (\S+)/gu)].map((m) => m[1] ?? "");
/** The body's lines as a page has them, each field the words it shows. */
export const read = async (file: Uint8Array): Promise<string[]> =>
  ((await laidOut(file)).get("body.md") ?? "")
    .trimEnd()
    .split("\n")
    .filter((l) => /^\{/u.test(l))
    .map((l) => l.replace(/^\{\w+\} (?:\[[^\]]*\] )?/u, "").replace(/⟦field [^:⟧]*: "([^"]*)"⟧/gu, "$1"));
/** What the references of the body show, in order. */
export const refs = async (file: Uint8Array): Promise<string[]> =>
  [...((await laidOut(file)).get("body.md") ?? "").replace(/^\s*↳.*$/gmu, "").matchAll(/⟦field REF[^:⟧]*: "([^"]*)"⟧/gu)].map((m) => m[1] ?? "");
