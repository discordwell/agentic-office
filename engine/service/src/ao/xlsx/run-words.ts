// A look typed in format.md with no ` · ` between its words, `bold size 14` or `bold, fill DDEBF7 and size 14`, parted into
// the words it runs together. A number format's code and the cell or style of a `like` run to their own end, whatever
// words they hold, and a font's name keeps the words of a face. What is between known words and none itself stays a word
// of its own, which a save refuses by name; words that take a look back, `take bold off`, are left whole.
import { borderTyped, isWholeBorder } from "./borders.ts";
import { FILTER_WORD } from "./filter-line.ts";
import { isLineWord } from "./line-words.ts";
import { isLook, isOfficeFace, isPlainLook } from "./look-words.ts";
import { mergeWord } from "./merge-line.ts";
import { noneOf } from "./taken-off.ts";

/** A word of the run: known, or not; `loose`: known only where every word of the run is. */
interface Piece {
  readonly text: string;
  readonly is: "known" | "loose" | "unknown";
}
const JOINS = /^(?:and|with|plus|\+|&)$/iu;
/** Words that say a look is not to be there, or only on a test, or what a cell may hold: their run is no list of looks to give. */
const TURNS = /^(?:remove|removed|clear|cleared|delete|drop|take|taken|off|never|except|unless|but|if|when|where|only|less|more|greater|than|between|must|allowed?|instead|was|un\w+)$/iu;
/** A side or a line no border's word takes, before the word: `left border` is no `left`, and no border on every side. */
const NO_SIDE = /^(?:left|right|inner|inside|outer|outside|side|vertical|horizontal|diagonal|dashed|dotted|hair\w*|double-?dashed)$/iu;
const CELL = /(?:^|!)\$?[A-Z]{1,3}\$?\d+$/u;
const MORE_CODE = /^(?:[^a-z]|(?:d+|m+|y+|h+|s+)(?![a-z]))/iu;
/** The longest look word, `top and bottom border medium 1F4E79`, in words. */
const LONGEST = 7;

/** How one word reads; null for one that is no look, or that runs to its own end, a face, a code, `like`. */
export function pieceOf(text: string): "known" | "loose" | null {
  if (/^(?:font|typeface|like|number|table)\b/iu.test(text) && !/^font (?:size|colou?r)\b/iu.test(text)) return null;
  if (/\bborders?\b/iu.test(text)) return noneOf(text) !== null || borderTyped(text).every(isWholeBorder) ? "known" : null;
  if (isPlainLook(text) || noneOf(text) !== null || mergeWord(text) !== null || FILTER_WORD.test(text) || isLineWord(text)) return "known";
  return isLook(text) ? "loose" : null;
}

/** The longest known word that starts at `k`, and where it ends. */
function longest(words: readonly string[], k: number): { readonly end: number; readonly piece: Piece } | null {
  for (let end = Math.min(words.length, k + LONGEST); end > k; end--) {
    const text = words.slice(k, end).join(" ").replace(/[,;]$/u, "");
    if (/[,;] /u.test(text)) continue;
    const is = pieceOf(text);
    if (is !== null) return { end, piece: { text, is } };
  }
  return null;
}
const noBorder = (words: readonly string[], k: number): boolean =>
  NO_SIDE.test(words[k] ?? "") && /^borders?$/iu.test(words[k + 1] ?? "");
const NAMED = /^(?:font|typeface|like|number|table)$/iu;
const starts = (words: readonly string[], k: number): boolean =>
  k >= words.length || JOINS.test(words[k] ?? "") || NAMED.test(words[k] ?? "") || longest(words, k) !== null;

/** Where a word that names something, a code, a face, a cell or a table, ends: right before the next word of a look. */
function namedEnd(words: readonly string[], k: number): number {
  const head = (words[k] ?? "").toLowerCase();
  if (head === "like") {
    const cell = words.findIndex((w, i) => i > k && CELL.test(w.replace(/[,;]$/u, "")));
    return cell < 0 ? words.length : cell + 1;
  }
  if (head === "table") {
    // The word after it is its name, `table Date`, but for a look's own in small letters, `table bold`.
    const next = words[k + 1] ?? "";
    const name = next === "" || (next === next.toLowerCase() && starts(words, k + 1)) ? k + 1 : k + 2;
    return /^TableStyle/u.test(words[name] ?? "") ? name + 1 : name;
  }
  const quoted = (i: number): boolean => (words.slice(k, i).join(" ").match(/"/gu)?.length ?? 0) % 2 === 1;
  // `Rockwell Extra Bold` is a face: the words bold and italic end only the name of one Office is known to have.
  const face = head === "font" || head === "typeface";
  for (let i = k + 2; i < words.length; i++) {
    // More of a code, `d mmm yyyy` or `# ##0`, is no look of its own.
    if (quoted(i) || !starts(words, i) || (!face && MORE_CODE.test(words[i] ?? ""))) continue;
    const own = face && /^(?:bold|italic)[,;]?$/iu.test(words[i] ?? "") && !isOfficeFace(words.slice(k + 1, i).join(" "));
    const ended = /[,;]$/u.test(words[i - 1] ?? "");
    if (!own || ended) return i;
  }
  return words.length;
}

/** Words of none added to the run's pieces, those beside each other one word. */
function add(out: Piece[], text: string): void {
  const last = out.at(-1);
  if (last?.is === "unknown") out[out.length - 1] = { text: `${last.text} ${text}`, is: "unknown" };
  else out.push({ text, is: "unknown" });
}

/** The words a run holds; null for a word that is one of a look already, or none that holds a known one. */
export function runParted(word: string): readonly string[] | null {
  const words = word.split(/ +/u);
  if (words.length < 2 || pieceOf(word) !== null || words.some((w) => TURNS.test(w.replace(/[,;]$/u, "")))) return null;
  const out: Piece[] = [];
  for (let k = 0; k < words.length; ) {
    const w = words[k] ?? "";
    if (JOINS.test(w)) {
      k++;
      continue;
    }
    if (NAMED.test(w) && longest(words, k) === null) {
      const end = namedEnd(words, k);
      out.push({ text: words.slice(k, end).join(" ").replace(/[,;]$/u, ""), is: "known" });
      k = end;
      continue;
    }
    if (noBorder(words, k)) {
      add(out, `${w} ${words[k + 1] ?? ""}`);
      k += 2;
      continue;
    }
    const known = longest(words, k);
    // A face followed by a word of none may be a longer name, `Arial Black`.
    const open = known !== null && isOfficeFace(known.piece.text) && !starts(words, known.end);
    if (known !== null && !open) {
      out.push(known.piece);
      k = known.end;
      continue;
    }
    add(out, w);
    k++;
  }
  const whole = out.every((p) => p.is !== "unknown");
  const sure = out.filter((p) => p.is === "known").length;
  if (out.length < 2 || (!whole && (sure === 0 || out.some((p) => p.is === "loose")))) return null;
  return out.map((p) => p.text.replace(/[,;]$/u, ""));
}
