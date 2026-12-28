// HTML's signs typed among the words of a line, `Safety &amp; care`, `North<br>South`, `<strong>free</strong>`, read as
// what they show: a person sees none in a document. A sign the file itself held before the save is words there, as in a text about HTML, and
// so is one typed between backticks or after a backslash.
export interface SignForm {
  /** The folder's sign for a line break, and for a no-break space. */
  readonly lineBreak: string;
  readonly noBreak: string;
  /** A character as the folder writes it among words. */
  readonly words: (c: string) => string;
  /** The words between a pair of tags as the folder marks them so; null for a tag it takes as typed, or none it knows. */
  readonly marked: (tag: string, words: string) => string | null;
}
export interface SignRead {
  readonly line: number;
  readonly typed: string;
  /** What it shows, in a receipt's words. */
  readonly shows: string;
}

const NAMED: Readonly<Record<string, string>> = {
  amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: "\u00A0", ndash: "–", mdash: "—", hellip: "…",
  lsquo: "‘", rsquo: "’", ldquo: "“", rdquo: "”", laquo: "«", raquo: "»", bull: "•", middot: "·", deg: "°",
  euro: "€", pound: "£", yen: "¥", cent: "¢", copy: "©", reg: "®", trade: "™", sect: "§", times: "×", divide: "÷",
  plusmn: "±", minus: "−", frac12: "½", frac14: "¼", frac34: "¾", le: "≤", ge: "≥", ne: "≠", larr: "←", rarr: "→",
};
const SIGN = /(?<!\\)<br ?\/?>|&(?:#(\d{2,6})|#x([0-9a-f]{2,5})|([a-z][a-z0-9]{1,6}));/giu;

/** The character a sign names; undefined for none, or for one that no text holds. */
function named(dec: string | undefined, hex: string | undefined, name: string): string | undefined {
  const code = dec !== undefined ? Number(dec) : hex !== undefined ? Number.parseInt(hex, 16) : null;
  if (code === null) return Object.hasOwn(NAMED, name) ? NAMED[name] : undefined;
  return code >= 32 && code <= 0x10ffff && (code < 0x7f || code > 0x9f) && (code < 0xd800 || code > 0xdfff) ? String.fromCodePoint(code) : undefined;
}

const PAIR = /(?<!\\)<(b|strong|i|em|del|strike)>([^<>|]+)<\/\1>/giu;
/** Words a folder marks with Markdown's signs, by the tag that stands for each. */
const MARKS: Readonly<Record<string, string>> = { strong: "**", em: "*", del: "~~", strike: "~~" };
/** The mark of a folder that reads `<b>` and `<i>` itself. */
export const marksIn = (tag: string, words: string): string | null => (MARKS[tag] === undefined ? null : `${MARKS[tag]}${words}${MARKS[tag]}`);
const SHOWS: Readonly<Record<string, string>> = { b: "bold", strong: "bold", i: "italic", em: "italic", del: "struck through", strike: "struck through" };
const PLAIN = "its words with no look, since a part of a cell has none of its own";

/** `lines` with such signs read in those `typed` names, and each read; `held`: the text the file had. */
export function signsRead(
  lines: readonly string[],
  typed: (line: string) => boolean,
  held: string,
  form: SignForm,
): { readonly lines: readonly string[]; readonly read: readonly SignRead[] } {
  const read: SignRead[] = [];
  const out = lines.map((l, k) => {
    if (!/[<&]/u.test(l) || !typed(l)) return l;
    const pairs = (part: string): string =>
      part.replace(PAIR, (all, tag: string, inner: string) => {
        const as = held.includes(`<${tag}>`) ? null : form.marked(tag.toLowerCase(), inner);
        if (as !== null) read.push({ line: k + 1, typed: `<${tag}>`, shows: as === inner ? PLAIN : (SHOWS[tag.toLowerCase()] ?? "") });
        return as ?? all;
      });
    const words = (part: string): string =>
      pairs(part).replace(SIGN, (sign: string, dec?: string, hex?: string, name = "") => {
        const is = sign.startsWith("<") ? "\n" : named(dec, hex, name);
        if (is === undefined || held.includes(sign)) return sign;
        const shows = is === "\n" ? "a line break" : is === "\u00A0" ? "a no-break space" : is;
        read.push({ line: k + 1, typed: sign, shows });
        return is === "\n" ? form.lineBreak : is === "\u00A0" ? form.noBreak : form.words(is);
      });
    return l.split(/(`[^`]*`)/u).map((part, i) => (i % 2 === 1 ? part : words(part))).join("");
  });
  return { lines: read.length === 0 ? lines : out, read };
}

/** What a receipt says of the signs read in one file, "" for none. */
export function signsSaid(read: readonly SignRead[]): string {
  const kinds = [...new Map(read.map((r) => [r.typed, r.shows]))];
  if (kinds.length === 0) return "";
  const each = kinds.slice(0, 4).map(([typed, shows], k) => `\`${typed}\`${k === 0 ? " is read" : ""} as ${shows}`);
  const more = kinds.length > 4 ? ` and ${kinds.length - 4} other signs of HTML so` : "";
  const keep = kinds.some(([typed]) => typed.startsWith("&")) ? "`&amp;amp;` for `&amp;`" : `\`\\${kinds[0]?.[0] ?? "<br>"}\``;
  const why = kinds.some(([, shows]) => shows === PLAIN) ? "" : `, as HTML shows ${kinds.length === 1 ? "it" : "them"}`;
  return `${each.join(", ")}${more}${why}; to write the signs themselves, type ${keep}`;
}
