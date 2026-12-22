// Chinese, Japanese and Korean words of a Word file whose own typeface was set for Latin letters alone: a run keeps a
// typeface for each script (ECMA-376 Part 1, 17.3.2.26), and a library that sets "the font" sets the Latin one, so
// these words go on showing in the one they had.
import { SLOT_TEXT, type FontRef } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import type { WordRead } from "./word-read.ts";
import { textsIn } from "./word-words.ts";

/** Typefaces made for these scripts whose name is written in Latin letters; another is known by its own name. */
const FACES =
  /^(?:microsoft (?:yahei|jhenghei)|sim(?:sun|hei)|nsimsun|kaiti|fangsong|dengxian|youyuan|lisu|st(?:song|kaiti|fangsong|xihei|heiti|zhongsong)|p?mingliu|dfkai-sb|(?:ms|yu|biz ud)p? ?p?(?:mincho|gothic)|meiryo|hiragino|osaka|malgun gothic|batang|gulim|dotum|gungsuh|nanum|noto (?:sans|serif) (?:cjk|sc|tc|jp|kr)|source han|pingfang|heiti|songti|apple sd gothic)/iu;
const NAMED = 3;

const face = (f: FontRef | undefined): string => (f !== undefined && "face" in f ? f.face : "");
const isAsian = (name: string): boolean => SLOT_TEXT.eastAsia.test(name) || FACES.test(name);

interface Unset {
  readonly asked: string;
  readonly shows: string;
  readonly words: string;
}

function unset(r: WordRead): Unset[] {
  return r.paras.flatMap((p) =>
    [...textsIn(p.para.pieces)].flatMap(({ text, props }): Unset[] => {
      if (!SLOT_TEXT.eastAsia.test(text)) return [];
      const [asked, shows] = [face(props.fonts?.ascii), face(props.fonts?.eastAsia)];
      return asked === shows || !isAsian(asked) ? [] : [{ asked, shows, words: text }];
    }),
  );
}

export function fontFindings(was: WordRead | null, now: WordRead): Finding[] {
  const had = new Set((was === null ? [] : unset(was)).map((u) => `${u.asked} ${u.shows}`));
  const all = unset(now).filter((u) => !had.has(`${u.asked} ${u.shows}`));
  return [...Map.groupBy(all, (u) => `${u.asked} ${u.shows}`).values()].flatMap((us): Finding[] => {
    const [u] = us;
    if (u === undefined) return [];
    const some = us.slice(0, NAMED).map((x) => `"${cut(x.words, 24)}"`).join(", ");
    return [
      {
        key: `font for Latin letters only ${u.asked}`,
        at: "the text",
        seen: `${some}${us.length > NAMED ? ` and ${us.length - NAMED} more` : ""} ${us.length === 1 ? "is" : "are"} set in ${u.asked} for Latin letters only, and ${us.length === 1 ? "shows" : "show"} in ${u.shows === "" ? "the document's own typeface" : u.shows}`,
        fix: `Set the run's East Asian typeface too: w:eastAsia="${u.asked}" in its w:rFonts`,
        rank: 1,
      },
    ];
  });
}
