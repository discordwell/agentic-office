// Lines of a Word file's text that begin with a bullet somebody typed and are no list, as a script leaves them that
// writes "• " before the words: the second line of such a one starts under the bullet, and not under the words. One whose
// indent sets the words apart from the bullet shows as a list does. Told only where a line wraps, as it is laid out.
import type { OpenDocument } from "@agentic-office/contracts";
import { sectionProps, setupOf } from "../../core/index.ts";
import { blocksLaid } from "../../core/drawn/measure.ts";
import { mergePara, styleParaProps } from "../../core/styles/index.ts";
import { cut, some, type Finding } from "./things.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

const TYPED = /^[•●▪◦‣■○]\s*\S/u;
/** So many lines that begin so are meant for a list; before one alone the sign may be anything. */
const SEVERAL = 2;
/** A negative indent of this, a twentieth of an inch in twips, sets the words apart from their bullet. */
const HANGS = 72;
const TWIPS = 20;
/** The widths of a typeface are known to a few in a hundred: a line this much wider than the text wraps for sure. */
const SURE = 1.05;

/** The words' second line starts under the bullet: the paragraph hangs nowhere, and takes more lines than its breaks make. */
function wrapsUnder({ view }: WordRead, p: TextPara, width: number): boolean {
  const { sheet } = view.wdoc;
  const look = mergePara(styleParaProps(sheet, p.para.styleId), p.para.para);
  if ((look.first ?? 0) <= -HANGS || /^(?:center|right|end)$/u.test(look.align ?? "")) return false;
  const [laid, typed] = [true, false].map((wrap) => blocksLaid(sheet, [p.para], width * SURE, undefined, wrap)?.lines ?? 0);
  return (laid ?? 0) > (typed ?? 0);
}

export function typedBullets(doc: OpenDocument): Finding[] {
  const read = wordRead(doc);
  const typed = read.paras.filter((p) => (p.label ?? "") === "" && p.heading === null && TYPED.test(p.words));
  const body = read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (typed.length < SEVERAL || body === undefined) return [];
  const sections = sectionProps(body);
  const under = typed.filter((p) => {
    const sect = sections.find((s) => s > p.para.at);
    if (sect === undefined) return false;
    const { width, margins } = setupOf(body, sect);
    return wrapsUnder(read, p, (width - margins.left - margins.right) / TWIPS);
  });
  if (under.length === 0) return [];
  const drawn = read.paras.find((p) => TYPED.test(`${(p.label ?? "").trim()}x`) && p.said !== "");
  const fix =
    drawn === undefined
      ? 'Give the lines the style "List Bullet" and take the typed bullets out, or set a tab behind each bullet, a left indent, and a hanging one of the same size (python-docx: `paragraph_format.left_indent = Pt(18)`, `first_line_indent = Pt(-18)`)'
      : `Take the typed bullets out and give the lines the list look of "${cut(drawn.said, 40)}" (its style and its w:numPr)`;
  return [
    {
      key: `typed bullets ${under.map((p) => p.words.slice(0, 24)).join("|")}`,
      at: "the text",
      seen: `${typed.length} lines begin with a typed bullet and are no list, so the second line of ${under.length === 1 ? "one" : under.length} starts under the bullet, not under the words: ${some(under.map((p) => `"${cut(p.said, 40)}"`))}`,
      fix,
      rank: 2,
    },
  ];
}
