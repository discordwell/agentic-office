// The header or footer that repeats a Word file's title on every page, where the file was given another title and the
// line was left: its pages then carry the name of a paper that this one is not.
import { headsShown, listed, pairedParas, wordRead, type Finding, type WordRead } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

/** A title of fewer letters or words is a mark or a name, "Q3", "Fernhill", which a header holds for itself. */
const LETTERS = 8;
const WORDS = 2;
/** More words than these are a sentence. */
const LONG = 24;

const plain = (t: string): string => t.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, "");
type Paragraph = WordRead["paras"][number];
const isStyled = (p: Paragraph): boolean => /^title$/iu.test(p.body?.style ?? "");

/** The title that a file begins with: its first line of words where that is a heading, or the one line in the style Title. */
function titleOf({ paras }: WordRead): Paragraph | null {
  const worded = paras.filter((p) => !p.cell && /\p{L}/u.test(p.words));
  const styled = worded.filter(isStyled);
  if (styled.length === 1) return styled[0] ?? null;
  const [first] = worded;
  return first?.heading === 1 ? first : null;
}

export function headKeepsTitle({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  const [old, is] = [wordRead(was), wordRead(now)];
  const [title, given] = [titleOf(old), titleOf(is)];
  if (title === null || given === null) return [];
  const words = plain(title.words);
  const count = title.words.trim().split(/\s+/u).length;
  if (words.length < LETTERS || count < WORDS || count > LONG || !((isStyled(title) && isStyled(given)) || pairedParas(old, is).to.get(title) === given)) return [];
  // One that the text or the new title still says is the file's own yet.
  if (is.paras.some((p) => plain(p.words).includes(words))) return [];
  const saying = (r: WordRead) => headsShown(r).filter((h) => h.lines.some((l) => plain(l).includes(words)));
  const left = saying(is);
  if (saying(old).length === 0 || left.length === 0) return [];
  const places = [...new Set(left.map((h) => h.at))];
  return [
    {
      key: `head keeps title ${words}`,
      at: `the ${listed(places)}`,
      seen: `still ${places.length === 1 ? "says" : "say"} ${quoted(title.words.trim(), 80)}, the title that the file had: it begins with ${quoted(given.words.trim(), 80)} now`,
      fix: "Write the new title there, or say in your reply that the line keeps the old one",
      rank: 1,
    },
  ];
}
