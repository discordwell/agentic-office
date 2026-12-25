// What LibreOffice leaves in a Word file that it makes from a web page: a style sheet's list of typefaces as the name of
// one, which Word looks up whole, has not, and shows in Cambria, but where it knows the first of the list by another name;
// and the margins that it gives every such file, 2 cm at the left and 1 cm at the right.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, sectionProps, type FontRef } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { textsIn } from "./word-words.ts";

/** First names of a list that Word shows in a typeface like them, or that are Cambria itself; and those it was not seen with that it may know too. */
const KNOWN =
  /^(?:helvetica|arial(?:mt)?|liberation (?:sans|serif)|geneva|andalus|segoe ui|lucida grande|futura|palatino|raleway|eurostile|myriad pro cond|calibri-bold|courier(?: new)?|times(?:[ -](?:new )?roman)?|cg times|cambria)$/iu;
const LATIN = /^[\x20-\x7e]+$/u;
/** In twips, as LibreOffice writes them, where the page leaves no room for a header. */
const WEB = Object.entries({ left: 1134, right: 567, top: 567, bottom: 567, header: 0, footer: 0, gutter: 0 });

const face = (f: FontRef | undefined): string => (f !== undefined && "face" in f ? f.face : "");
/** The typeface a list begins with, where Word shows the whole in another. */
function firstOf(name: string): string | null {
  const first = name.split(";")[0]?.trim() ?? "";
  return name.includes(";") && LATIN.test(name) && first !== "" && !KNOWN.test(first) ? first : null;
}

function lists(read: WordRead): Finding[] {
  const lines = read.paras.filter((p) => p.words !== "");
  const facesIn = (p: TextPara): string[] => [...new Set([...textsIn(p.para.pieces)].filter((t) => /[\p{L}\p{N}]/u.test(t.text)).map((t) => face(t.props.fonts?.ascii)))];
  return [...Map.groupBy(lines.flatMap((p) => facesIn(p).map((name) => ({ name, said: `"${cut(p.words, 40)}"` }))), (x) => x.name)].flatMap(([name, at]): Finding[] => {
    const first = firstOf(name);
    if (first === null) return [];
    const [are, them] = at.length === 1 ? ["is", "it"] : ["are", "them"];
    const which = at.length === 1 ? `the line ${at[0]?.said ?? ""}` : `${at.length === lines.length ? "" : `${at.length} of `}its ${lines.length} lines (${at[0]?.said ?? ""} the first)`;
    return [
      {
        key: `font list ${name}`,
        at: "the text",
        seen: `${which} ${are} set in "${name}", a list of typefaces that Word takes for the name of one: it has none of that name and shows ${them} in another, as Cambria`,
        fix: `Name one typeface wherever a w:rFonts has the list, in word/styles.xml and word/document.xml: w:ascii="${first}" w:hAnsi="${first}"`,
        rank: 2,
      },
    ];
  });
}

function margins(read: WordRead): Finding[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const pages = body === undefined ? [] : sectionProps(body).map((at) => child(body, at, "w:pgMar"));
  if (body === undefined || pages.length === 0 || !pages.every((at) => at >= 0 && WEB.every(([side, twips]) => Number(attr(body, at, "w", side) ?? NaN) === twips))) return [];
  return [
    {
      key: "web margins",
      at: "the pages",
      seen: "their margins are 2 cm at the left and 1 cm at the right, which LibreOffice gives every file that it makes from a web page: the text stands off the middle",
      fix: "Make both 1.5 cm, which leaves the text as wide as it is (python-docx: section.left_margin = section.right_margin = Cm(1.5))",
      rank: 3,
    },
  ];
}

export function fromWeb(doc: OpenDocument): Finding[] {
  const read = wordRead(doc);
  return [...lists(read), ...margins(read)];
}
