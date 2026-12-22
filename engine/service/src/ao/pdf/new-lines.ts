// A new line of a page's file, put on the page as its own print: its words, "# " before a heading's, and in braces
// before them what it says of its place and look, `{40% down, 12% across, 14 pt, red, "Songti SC"} text`; what it
// does not say it takes from the line before it. And in the folder's words what a save made of it.
import type { NewAnswer, NewLine, NewRefusal, Said } from "../../core/pdf/print/index.ts";

/** The forms a line's braces take, as a refusal shows them. */
export const NEW_FORMS = "`{N% down, N% across, N pt, bold, red, \"Font name\"} text`, with only those it needs, or `centred` or `right` for its side";

const COLOURS: Readonly<Record<string, string>> = {
  black: "#000000",
  white: "#ffffff",
  grey: "#666666",
  gray: "#666666",
  red: "#c00000",
  blue: "#1f4e9e",
  green: "#1e7b34",
  orange: "#c55a11",
  yellow: "#ffc000",
  purple: "#7030a0",
};
const NOTHING: Said = { down: null, across: null, side: null, size: null, colour: null, bold: null, italic: null, font: null };

function part(text: string): Partial<Said> | null {
  const t = text.trim();
  const share = /^(\d+(?:\.\d+)?)\s*% (down|across)$/iu.exec(t);
  if (share !== null) {
    const n = Number(share[1]);
    return n > 100 ? null : share[2]?.toLowerCase() === "down" ? { down: n } : { across: n };
  }
  const size = /^(\d+(?:\.\d+)?)\s*pt$/iu.exec(t);
  if (size !== null) return Number(size[1]) >= 4 && Number(size[1]) <= 200 ? { size: Number(size[1]) } : null;
  const font = /^["“](.+)["”]$/u.exec(t);
  if (font !== null) return { font: font[1] ?? null };
  if (/^#[0-9a-f]{6}$/iu.test(t)) return { colour: t.toLowerCase() };
  const word = t.toLowerCase();
  if (word in COLOURS) return { colour: COLOURS[word] ?? null };
  if (/^cent(?:red|re|er|ered)$/u.test(word)) return { side: "centre" };
  if (word === "left" || word === "right") return { side: word };
  if (word === "bold") return { bold: true };
  if (word === "italic") return { italic: true };
  return word === "regular" ? { bold: false, italic: false } : null;
}

/** A new line read: its words with what it says of itself, or the part of its braces ao does not read. */
export function newLineOf(line: string): { readonly text: string; readonly heading: boolean; readonly said: Said } | { readonly unread: string } {
  const braces = /^\{([^}]*)\}\s*(.*)$/u.exec(line.trim());
  const rest = braces?.[2] ?? line.trim();
  const heading = /^#+\s+/u.exec(rest);
  let said = NOTHING;
  for (const p of (braces?.[1] ?? "").split(/,(?=(?:[^"“”]*["“][^"“”]*["”])*[^"“”]*$)/u).filter((x) => x.trim() !== "")) {
    const one = part(p);
    if (one === null) return { unread: p.trim() };
    said = { ...said, ...one };
  }
  return { text: heading === null ? rest : rest.slice(heading[0].length), heading: heading !== null, said };
}

const quoted = (list: readonly string[]): string => list.map((c) => `"${c}"`).join(", ");
const short = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);

/** Why a new line was not printed, and what to write. */
export function newWhy(r: NewRefusal, l: NewLine): string {
  switch (r.why) {
    case "letters":
      return `no font of the file or of this machine holds ${quoted(r.missing.slice(0, 12))}${r.missing.length > 12 ? " and more" : ""}: name one that does (\`{"Font name"} ${short(l.text)}\`), once it is installed here or stands as a .ttf, .otf or .ttc beside the PDF`;
    case "shaped":
      return `${quoted(r.missing.slice(0, 8))} ${r.missing.length === 1 ? "is a letter that joins or turns with those beside it" : "are letters that join or turn with those beside them"}, which ao does not set on a page: tell the user, or make the page in Word and bring it in with page-order.md`;
    case "where":
      return `the page is a scan, and ao cannot tell its free places from its words: look at the page, and say where the line goes (\`{N% down, N% across} ${short(l.text)}\`)`;
    case "wide":
      return `a word of it is wider than the page's text at ${r.size} pt: write it smaller (\`{${Math.max(4, Math.floor(r.size * 0.7))} pt} ${short(l.text)}\`)`;
    case "taken": {
      const on = r.on === "edge" ? "it would run off the paper" : r.on === "drawing" ? "it would stand on a line or a picture" : `it would stand on "${short(r.on.words)}"`;
      const free = r.free === null ? "and the page has no free place of its size: write it shorter or smaller, or on a page of its own (`new page` in page-order.md)" : `and the page is free for it at ${r.free}% down: write \`{${r.free}% down} ${short(l.text)}\``;
      return `${on} there (${r.down}% down), ${free}`;
    }
  }
}

/** What the page prints now of a new line. */
export function newNow(a: Extract<NewAnswer, { readonly rows: unknown }>): string {
  const rows = a.rows.length === 1 ? "" : ` on ${a.rows.length} lines`;
  const instead = a.instead.map((x) => `, as ${x.wanted} is not at hand with these letters`);
  return `"${short(a.line.text)}" is printed${rows} ${a.down}% down the page, ${a.size} pt, in ${a.fonts.join(" and ")}${instead[0] ?? ""}`;
}
