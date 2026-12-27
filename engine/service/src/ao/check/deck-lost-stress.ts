// Words that stood out in a line of a slide, bold, in italics, underlined or raised, where the line was written anew and
// all of it is plain now, or all of it stands out: a script that sets a paragraph's whole text puts it into one run.
import { effectiveRun, type DeckModel, type SlideModel } from "../../core/pml/index.ts";
import { ownLookLost, type Both, type Held } from "./deck-lost-looks.ts";
import { slideName } from "./deck-things.ts";
import { cut, some, type Finding } from "./things.ts";

/** A line of fewer words than this shows no more what its words were to stand out from. */
const FEW = 3;

type Mark = "bold" | "in italics" | "underlined" | "raised" | "lowered";
interface Run {
  readonly text: string;
  readonly marks: ReadonlySet<Mark>;
}

/** The runs of each paragraph of a text that have words, each with how it stands out. */
function linesOf(deck: DeckModel, slide: SlideModel, { body, at }: Held): Run[][] {
  return body.paragraphs.map((para, k) =>
    para.runs.flatMap((r, n): Run[] => {
      if (r.kind !== "text" || !/[\p{L}\p{N}]/u.test(r.text)) return [];
      const { bold, italic } = effectiveRun(deck, slide, at, k, n);
      const { underline = "none", baseline = 0, link } = r.props;
      const marks: (Mark | false)[] = [bold && "bold", italic && "in italics", underline !== "none" && link === undefined && "underlined", baseline > 0 && "raised", baseline < 0 && "lowered"];
      return [{ text: r.text, marks: new Set(marks.filter((m) => m !== false)) }];
    }),
  );
}
const textOf = (runs: readonly Run[]): string => runs.map((r) => r.text).join("").replace(/\s+/gu, " ").trim();
/** The words of a line that stand out so, those that stand apart in it with a gap between them. */
const wordsSo = (line: readonly Run[], mark: Mark): string =>
  line.reduce((text, r, i) => (r.marks.has(mark) ? `${text}${text !== "" && line[i - 1]?.marks.has(mark) !== true ? " … " : ""}${r.text}` : text), "").replace(/\s+/gu, " ").trim();

/** Whether raised letters stand in a text written anew behind a sign of the same sort: the "rd" of "3rd" in "the 23rd", and not in "record". */
function isThere(line: readonly Run[], r: Run, text: string): boolean {
  const before = line.slice(0, line.indexOf(r)).map((x) => x.text).join("").at(-1) ?? "";
  const behind = [/\p{L}/u, /\p{N}/u].find((sort) => sort.test(before))?.source;
  const own = r.text.trim().replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  return new RegExp(`${behind === undefined ? "" : `(?<=${behind})`}${own}(?![\\p{L}\\p{N}])`, "u").test(text);
}

interface Lost {
  readonly mark: Mark;
  /** Whether the whole line stands out now. */
  readonly spread: boolean;
  readonly words: string;
  readonly slide: SlideModel;
}

function lostIn(was: readonly Run[], now: readonly Run[], slide: SlideModel): Lost[] {
  const [before, after] = [textOf(was), textOf(now)];
  if (before === after || after.split(" ").length < FEW) return [];
  return (["bold", "in italics", "underlined", "raised", "lowered"] as const).flatMap((mark): Lost[] => {
    const marked = was.filter((r) => r.marks.has(mark));
    const left = now.filter((r) => r.marks.has(mark));
    if (marked.length === 0 || marked.length === was.length || (left.length > 0 && left.length < now.length)) return [];
    const words = wordsSo(was, mark);
    // A label that was taken out, "New:", has no words that stand for it.
    if (before.includes(`${words.replace(/:$/u, "")}:`) && !after.includes(":")) return [];
    // A raised "rd" goes with its number's words in another tongue; a sign that is there still was to be raised.
    if ((mark === "raised" || mark === "lowered") && (left.length > 0 || !marked.every((r) => isThere(was, r, after)))) return [];
    return [{ mark, spread: left.length > 0, words, slide }];
  });
}

export function lostStress(old: DeckModel, now: DeckModel, texts: readonly Both[]): Finding[] {
  const lost = texts.flatMap((t) => {
    if (t.was.words === t.now.words || ownLookLost(old, now, t) !== null) return [];
    const [a, b] = [linesOf(old, t.from, t.was), linesOf(now, t.slide, t.now)];
    return a.length !== b.length ? [] : a.flatMap((line, k) => lostIn(line, b[k] ?? [], t.slide));
  });
  return [false, true].flatMap((spread): Finding[] => {
    const those = lost.filter((l) => l.spread === spread);
    const [first] = those;
    if (first === undefined) return [];
    const alone = those.every((l) => l.slide === first.slide);
    const named = those.map((l) => `"${cut(l.words, 40)}"${alone ? "" : ` on slide ${now.slides.indexOf(l.slide) + 1}`} (${l.mark})`);
    const one = those.length === 1;
    return [
      {
        key: `look lost ${spread ? "all of a line" : "stress"} ${those.map((l) => `${now.slides.indexOf(l.slide)} ${l.words.slice(0, 40)}`).join("|")}`,
        at: alone ? slideName(now, first.slide) : "the deck",
        seen: spread
          ? `${one ? "a line that was" : "lines that were"} written anew ${one ? "stands" : "stand"} out from end to end, where only some words did: ${some(named)}`
          : `${one ? "a line that was" : "lines that were"} written anew ${one ? "is" : "are"} plain now, where some words stood out: ${some(named)}`,
        fix: `Give ${spread ? `that look only to the words that stand for ${one ? "it" : "them"} now` : `the words that stand for ${one ? "it" : "them"} now that look again`}: write a line's words into its runs, not all into one`,
        rank: 2,
      },
    ];
  });
}
