// Chinese, Japanese and Korean words whose own typeface was set for Latin letters alone: a run keeps a typeface for each
// script (ECMA-376 Part 1, 17.3.2.26 in Word, 21.1.2.3.3 in a slide), and a library that sets "the font" sets the Latin
// one, so these words go on showing in the one they had.
import { SLOT_TEXT } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";

/** Typefaces made for these scripts whose name is written in Latin letters; another is known by its own name. */
const FACES =
  /^(?:microsoft (?:yahei|jhenghei)|sim(?:sun|hei)|nsimsun|kaiti|fangsong|dengxian|youyuan|lisu|st(?:song|kaiti|fangsong|xihei|heiti|zhongsong)|p?mingliu|dfkai-sb|(?:ms|yu|biz ud)p? ?p?(?:mincho|gothic)|meiryo|hiragino|osaka|malgun gothic|batang|gulim|dotum|gungsuh|nanum|noto (?:sans|serif) (?:cjk|sc|tc|jp|kr)|source han|pingfang|heiti|songti|apple sd gothic)/iu;
const NAMED = 3;

export interface Unset {
  readonly asked: string;
  readonly shows: string;
  readonly words: string;
  /** Where the words stand, where the file has more than one place. */
  readonly at?: string;
}

/** The words of a run where they show in another typeface than the one set on it; none where they show in it. */
export function unsetIn(words: string, asked: string, shows: string): Unset[] {
  const asian = SLOT_TEXT.eastAsia.test(asked) || FACES.test(asked);
  return !SLOT_TEXT.eastAsia.test(words) || asked === shows || !asian ? [] : [{ asked, shows, words }];
}

/** `whole`: where words stand that are in more than one place; `own`: whose typeface shows where a run names none; `fix`: how a font is set for these scripts. */
export function fontsSaid(was: readonly Unset[], now: readonly Unset[], { whole, own, fix }: { readonly whole: string; readonly own: string; readonly fix: (font: string) => string }): Finding[] {
  const had = new Set(was.map((u) => `${u.asked} ${u.shows}`));
  const all = now.filter((u) => !had.has(`${u.asked} ${u.shows}`));
  return [...Map.groupBy(all, (u) => `${u.asked} ${u.shows}`).values()].flatMap((us): Finding[] => {
    const [u] = us;
    if (u === undefined) return [];
    const some = us.slice(0, NAMED).map((x) => `"${cut(x.words, 24)}"`).join(", ");
    const [are, show] = us.length === 1 ? ["is", "shows"] : ["are", "show"];
    const places = [...new Set(us.map((x) => x.at ?? ""))];
    return [
      {
        key: `font for Latin letters only ${u.asked}`,
        at: places.length === 1 && places[0] !== "" ? (places[0] ?? whole) : whole,
        seen: `${some}${us.length > NAMED ? ` and ${us.length - NAMED} more` : ""} ${are} set in ${u.asked} for Latin letters only, and ${show} in ${u.shows === "" ? `${own}'s own typeface` : u.shows}`,
        fix: fix(u.asked),
        rank: 1,
      },
    ];
  });
}
