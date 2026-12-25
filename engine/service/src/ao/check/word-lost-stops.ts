// The full stop between two sentences, gone with the words that a change wrote otherwise before it: "10 a.m. to 4 p.m.
// One parent wrote" as "10am–4pm One parent wrote", where the stop of "p.m." ended the sentence too. Sure only where the
// next word begins sentences and no names, and began this one in the old file.
import { cut, type Finding } from "./things.ts";
import type { WordRead } from "./word-read.ts";

/** Words with a capital where a sentence begins, and in no name when a small word follows them. */
const OPENS: ReadonlySet<string> = new Set(
  ("The A An One It We They He She You This That These Those There Its Our Their His Her My If When While After Before Since As Although Because But And So Or In On At For From With By To " +
    "Every Under All Each Some Many Most No Not Please Two Three What Where How Why Who Then Here Now").split(" "),
);
/** The last word before such a word, that word and the small one after it. */
const JOIN = /(?<!\S)(\S+) (\p{Lu}[\p{Ll}’']*)(?= (\p{Ll}[\p{L}’'-]*))/gu;
const ENDED = /[.!?…]["'”’)\]]*$/u;
const GOES_ON = /[\p{L}\p{N}%]$/u;

const joinsIn = (text: string): { readonly last: string; readonly next: string }[] =>
  [...text.matchAll(JOIN)].flatMap(([, last = "", word = "", after = ""]) => (OPENS.has(word) ? [{ last, next: `${word} ${after}` }] : []));

export function lostStops(was: WordRead, now: WordRead): Finding[] {
  const stood = new Set(was.paras.map((p) => p.said));
  const fresh = now.paras.filter((p) => !stood.has(p.said)).flatMap((p) => joinsIn(p.said).flatMap((j) => (GOES_ON.test(j.last) ? [{ ...j, said: p.said }] : [])));
  if (fresh.length === 0) return [];
  const old = was.paras.flatMap((p) => joinsIn(p.said));
  const [began, ran] = [ENDED, GOES_ON].map((end) => new Set(old.filter((j) => end.test(j.last)).map((j) => j.next)));
  return fresh
    .filter((j) => began?.has(j.next) === true && ran?.has(j.next) !== true)
    .map((j) => ({
      key: `lost stop ${j.last} ${j.next}`,
      at: `the paragraph "${cut(j.said)}"`,
      seen: `two sentences run into each other, "${j.last} ${j.next}", as the full stop between them went with the words before it`,
      fix: `Put one after "${j.last}"`,
      rank: 2,
    }));
}
