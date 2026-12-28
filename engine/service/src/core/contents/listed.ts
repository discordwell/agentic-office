// The words of a paragraph as its entry in a list of contents has them, in match notation: its own, those of its links
// and controls, what its fields show, and a symbol that has a character as that. What else it shows, an equation or a
// picture, no entry written here holds.
import { removes } from "../revisions/read/shape.ts";
import { attr, type Named, type Piece } from "../wml/index.ts";

export interface Listed {
  readonly text: string;
  /** What it shows that its entry goes without, each kind once: "an equation". */
  readonly left: readonly string[];
}

/** The fonts whose signs are no characters but places in the font. */
const SIGNS = /^(?:symbol|wingdings.*|webdings|(?:itc )?zapf ?dingbats|marlett|mt extra)$/iu;

/** The character of a symbol, by its code and its font; "" for a sign that its font alone draws. */
function symbolShown(char: string, font: string): string {
  const code = Number.parseInt(char, 16);
  const own = Number.isNaN(code) || code < 0x20 || (code >= 0xd800 && code <= 0xf8ff) || SIGNS.test(font);
  return own ? "" : String.fromCodePoint(code);
}

/** The character of element `i` where it is a symbol that has one, else "". */
export const symbolAt = (n: Named, i: number): string =>
  n.name[i] === "w:sym" ? symbolShown(attr(n, i, "w", "char") ?? "", attr(n, i, "w", "font") ?? "") : "";

/** What an object adds to an entry, or what the entry lacks for it. A note's mark is no part of one, in Word too. */
function objectListed(p: Extract<Piece, { k: "object" }>): Listed {
  const lacks = (what: string): Listed => ({ text: "", left: [what] });
  const [, char = "", font = ""] = /^symbol ([\dA-F]+)(?: (.*))?$/u.exec(p.label) ?? [];
  const sign = symbolShown(char, font);
  if (char !== "") return sign === "" ? lacks("a symbol") : { text: sign, left: [] };
  if (p.construct === "symbol") return lacks("an equation");
  if (p.construct === "drawing.inline") return lacks(p.label === "embedded object" ? "an object" : "a picture");
  return { text: "", left: [] };
}

function pieceListed(p: Piece): Listed {
  if (p.k === "mark" || ("revs" in p && removes(p.revs))) return { text: "", left: [] };
  if (p.k === "link" || p.k === "control") return listedIn(p.children);
  if (p.k === "field") {
    if (p.form?.k === "list") return { text: p.form.entries[p.form.chosen] ?? "", left: [] };
    return p.box === undefined ? listedIn(p.result) : { text: "", left: [] };
  }
  if (p.k === "object") return objectListed(p);
  if (p.props.vanish === true) return { text: "", left: [] };
  return { text: p.k === "text" ? p.text : p.k === "tab" ? "⇥" : "↵", left: [] };
}

const READ = new WeakMap<readonly Piece[], Listed>();

export function listedIn(pieces: readonly Piece[]): Listed {
  const hit = READ.get(pieces);
  if (hit !== undefined) return hit;
  const all = pieces.map(pieceListed);
  const listed = { text: all.map((x) => x.text).join(""), left: [...new Set(all.flatMap((x) => x.left))] };
  READ.set(pieces, listed);
  return listed;
}
