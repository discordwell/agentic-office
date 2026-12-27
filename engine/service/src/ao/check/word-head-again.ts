// The head or the foot that every page of a Word file carries, written once more as a line of its text: whoever reads a
// model paper as plain text meets its head among the lines, and writes it into the new one, whose pages have it already.
// No title is meant that a running head repeats, nor a name alone, which stands under a signature too.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, type Finding } from "./things.ts";
import { breaks, pairedParas, storyLines, wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { sameFile } from "./word-rebuilt.ts";

/** Fewer letters tell nothing. */
const TELLING = 8;
/** A sentence of the text, after which no title and no letter's own head comes. */
const SENTENCE = 8;
const SMALL = "of|the|and|for|de|du|des|der|die|das|van|von|den|og|och|y|e|et|la|le|&";
/** A name alone, each word with a capital: "Bracken Choir", "Friends of the Tannery". */
const NAME = new RegExp(`^(?:(?:\\p{Lu}[\\p{L}\\p{M}'’.&-]*|${SMALL})(?:\\s+|$))+$`, "u");

const squeezed = (t: string): string => t.replace(/\s+/gu, "").toLowerCase();

interface Head {
  readonly at: "header" | "footer";
  readonly words: string;
}

/** What each page of the section shows at its head and at its foot, one after the other; none for one that some of its pages show otherwise. */
function headsOf(read: WordRead, section: number): Head[] {
  return (["hdr", "ftr"] as const).flatMap((kind) => {
    const shown = read.view.wdoc.stories.filter((s) => s.scope.startsWith(kind)).flatMap((s) => (s.shows ?? []).filter((p) => p.section === section).map((p) => ({ pages: p.pages, words: storyLines(read, s.scope).join(" ") })));
    const pages = new Set(shown.map((s) => s.pages));
    const all = pages.has("every") || (pages.has("first") && pages.has("other")) || (pages.has("odd") && pages.has("even"));
    const [one, ...others] = new Map(shown.map((s) => [squeezed(s.words), s.words])).values();
    return !all || one === undefined || others.length > 0 ? [] : [{ at: kind === "hdr" ? "header" : "footer", words: one } as const];
  });
}

const tells = ({ words }: Head): boolean => squeezed(words).length >= TELLING && !NAME.test(words.trim());
/** A title's own style, which has no level of a heading. */
const isTitle = (p: TextPara): boolean => p.heading !== null || /^(?:sub)?title$/iu.test(p.body?.style ?? "");
const isSentence = (p: TextPara): boolean => p.heading === null && !p.cell && p.said.split(" ").length >= SENTENCE && /[.!?:]["”’)]?$/u.test(p.said);

/** How many lines from the first of these on say together what the head says; 0 where they do not. */
function linesOfHead(lines: readonly TextPara[], head: Head): number {
  const whole = squeezed(head.words);
  let said = "";
  for (const [k, p] of lines.entries()) {
    if (p.cell || isTitle(p) || p.said === "") return 0;
    said += squeezed(p.said);
    if (said === whole) return k + 1;
    if (!whole.startsWith(said)) return 0;
  }
  return 0;
}

/** The lines of the text that say what the pages' head or foot says, each with where that is; `was`, the file as it was. */
export function headAgain(was: OpenDocument | null, doc: OpenDocument): Finding[] {
  const had = new Set(was === null ? [] : linesOfHeads(was).map((f) => f.key));
  const found = linesOfHeads(doc).filter((f) => !had.has(f.key));
  if (was === null || found.length === 0) return found;
  // In a letter worked on, unlike one made anew from a model, an address may be asked for under the name.
  const [old, now] = [wordRead(was), wordRead(doc)];
  return sameFile(old, now, pairedParas(old, now)) ? found.map((f) => ({ ...f, fix: `${f.fix}, unless it was asked for there` })) : found;
}

function linesOfHeads(doc: OpenDocument): Finding[] {
  const read = wordRead(doc);
  const lines = read.paras.filter((p) => p.said !== "" || breaks(p.para));
  const begun = lines.findIndex(isSentence);
  if (begun < 0) return [];
  let section = 1;
  return lines.flatMap((p, k): Finding[] => {
    const own = section;
    if (p.para.sect >= 0) section++;
    const before = lines[k - 1];
    // A line that opens a page is that page's title; one that a colon leads to was to be given.
    if (k <= begun || before === undefined || breaks(before.para) || p.para.para.pageBreak === true || before.said.endsWith(":")) return [];
    const [found] = headsOf(read, own).filter(tells).flatMap((head) => {
      const count = linesOfHead(lines.slice(k), head);
      return count === 0 ? [] : [{ head, count }];
    });
    if (found === undefined) return [];
    const [said, is, them] = found.count === 1 ? ["this line stands", "is", "it"] : [`this line and the ${found.count === 2 ? "next" : `next ${found.count - 1}`} stand`, "are", "them"];
    return [
      {
        key: `head again ${squeezed(found.head.words)}`,
        at: `the text ("${cut(p.said)}")`,
        seen: `${said} in the ${found.head.at} already, which every page shows, and ${is} printed once more here`,
        fix: `Take ${them} out of the text`,
        rank: 2,
      },
    ];
  });
}
