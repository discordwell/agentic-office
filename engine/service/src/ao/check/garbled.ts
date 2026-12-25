// Letters read in another encoding than their own: "cafÃ©" for café and "itâ€™s" for it’s, where a program took UTF-8
// for Windows' or Latin 1 letters, and "Zo�", where it could not read one at all. Good words come near to that: “MANHÃ”
// before a closing quotation mark, or « café » with a space that holds the line, so that two such signs prove nothing by
// themselves, unless a letter follows them in the word or the text shows it elsewhere.

/** The letters of Windows' encoding from 0x80 to 0x9F; from there on to 0xFF each is its own number. */
const WINDOWS = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ";
const byteOf = (ch: string): number => {
  const at = WINDOWS.indexOf(ch);
  return at < 0 ? (ch.codePointAt(0) ?? 0) : 0x80 + at;
};
const NEXT = `[\\u0080-\\u00bf${[...WINDOWS].filter((c) => c > "ÿ").join("")}]`;
const RUN = new RegExp(`(?:[Â-ß]${NEXT}|[à-ï]${NEXT}{2}|[ð-ô]${NEXT}{3})+`, "gu");
/** The signs that may stand right behind a letter of a good word. */
const SIGNS = /^[\p{L}‚„…‘’“”–—‹›«»•·™®\u00a0]+$/u;
/** No good word ends so: a mark that opens a quotation behind a Portuguese letter, and a space that holds the line behind Â. */
const NEVER = /[ÂÃ][«‹„‚]|Â\u00a0/u;
/** Latin letters and signs, which one pair of bytes gives; of other scripts it takes two letters in a row. */
const LATIN = /^[\u00a0-\u024f]+$/u;

const UTF8 = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
/** The letters that the bytes of a run stand for; null where they are none. */
function meant(run: string): string | null {
  try {
    return UTF8.decode(Uint8Array.from(run, byteOf));
  } catch {
    return null;
  }
}

interface Run {
  readonly at: number;
  readonly to: number;
  readonly isSure: boolean;
}
function runsIn(text: string): Run[] {
  return [...text.matchAll(RUN)].flatMap((m): Run[] => {
    const [run, at] = [m[0], m.index];
    const letters = meant(run);
    if (letters === null || (!LATIN.test(letters) && /^[Â-ß]/u.test(run) && [...letters].length < 2)) return [];
    const isOnlySigns = SIGNS.test(run) && [...run].filter((c) => !/\p{L}/u.test(c)).length === [...run].length - [...letters].length;
    const isBare = isOnlySigns && !/^\p{L}/u.test(text.slice(at + run.length)) && !NEVER.test(run);
    return [{ at, to: at + run.length, isSure: !isBare }];
  });
}

/** The words of a text with such letters, as they stand there. */
export function garbledIn(text: string): string[] {
  const runs = /[Â-ô]/u.test(text) ? runsIn(text) : [];
  const wrong = [...(runs.some((r) => r.isSure) ? runs : []).map((r) => r.at), ...[...text.matchAll(/\ufffd/gu)].map((m) => m.index)];
  const words = [...text.matchAll(/[^\s\u00a0]+/gu)].map((m) => ({ word: m[0], from: m.index, to: m.index + m[0].length }));
  return words.filter(({ from, to }) => wrong.some((at) => at >= from && at < to)).map(({ word }) => word);
}
