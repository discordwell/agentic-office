// A new piece's line as people write it, given as the folder writes it, before anything else reads it: its kind by
// another word (`image`, `textbox`, `rect`), its facts (people-facts.ts), a shape's name in quotes, a picture in Markdown
// or with its file's name first (people-pictures.ts), an icon by its name, SVG with no `drawing` line over it, an arrow
// by the bare words of the pieces it joins, the notes (notes-line.ts), and the pieces of a new group, which a save puts
// on the slide one by one. The file keeps its count of lines. A line the folder shows is as it was; one under an anchor
// of the deck, or that names a placeholder of its slide's layout, keeps its kind.
import { headOf, holdsBox, newKind } from "@agentic-office/service/ao/deck";
import { iconPath, resolveIcon } from "@agentic-office/service/core/icons";
import { presetNamed } from "@agentic-office/service/core/pieces";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { groundRead } from "./ground.ts";
import { arrowsNamed } from "./people-arrows.ts";
import { notesLine, notesSaid } from "./notes-line.ts";
import { factsRead } from "./people-facts.ts";
import { fileLast } from "./people-pictures.ts";
import { blocksTyped, boxTyped, itemsKeyed } from "./typed-boxes.ts";

/** The words that name a piece of a kind where its line gives a box; with none they are words of the slide. */
const KINDS: ReadonlyMap<string, string> = new Map(
  Object.entries({
    picture: ["image", "img", "photo", "photograph", "logo"],
    "text box": ["textbox", "text-box", "text", "label"],
    drawing: ["svg"],
    rectangle: ["box", "rect", "square", "shape", "panel", "banner", "band"],
    "rounded rectangle": ["rounded box", "rounded rect", "round rectangle", "rounded square"],
    "rounded callout": ["callout", "speech bubble"],
    line: ["divider", "separator", "rule", "horizontal line", "horizontal rule"],
  }).flatMap(([kind, words]) => words.map((w) => [w, kind] as const)),
);

/** The words a line starts with, a name in quotes after them, and the rest from its first fact, its box or its colon. */
const START = /^([A-Za-z][\w -]*?)(?: "[^"]*")?(?=\s*(?: · | x (?:-?[\d.]+|\w+) y |:|$))(.*)$/u;
/** A picture's line with no box, told from words by its file. */
const FILE = /^(?:image|img|photo|photograph|logo)(?=(?: "[^"]*")?: .+\.(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg|emf|wmf)$)/iu;
/** `![what it shows](photo.png) · x … y … w … h …`. */
const MARKDOWN = /^!\[([^\]]*)\]\(\s*<?(.+?)>?\s*\)\s*(.*)$/u;

/** The folder's name of the piece the words before a box start, null where they name none. */
function kindOf(words: string): string | null {
  const typed = words.toLowerCase();
  const bare = typed.replace(/^shape (?:· )?(?=\S)|(?<=\S) shape$/u, "");
  const said = presetNamed(bare) === null ? typed : bare;
  const known = KINDS.get(said);
  if (known !== undefined) return known;
  if (presetNamed(said) !== null) return said;
  const kind = newKind(said);
  return kind === null || kind === "placeholder" ? null : said;
}

const ICON = /^icon(?: "([^"]+)"| · (?!x )([a-z][\w -]*?)| ([a-z][\w -]*?))(?= · | x )(.*)$/iu;
const BOX = /x \S+ y \S+ w (\S+) h (\S+)/u;
/** The colour an icon's line gives it: its fill's, outline's or words', or one named alone. */
const COLOUR = /(?: · )(?:(?:fill|outline(?: [\d.]+ pt)?|words|colou?r) )?((?:accent[1-6]|dk[12]|lt[12]|tx[12]|bg[12])|[0-9A-Fa-f]{6})\b/u;

/** An icon by its name as a drawing of it in its box, `icon "leaf" · x … y … w … h … · accent1`; null for any other line. */
function iconLine(s: string): string | null {
  const m = ICON.exec(s);
  const box = BOX.exec(s);
  const name = m?.[1] ?? m?.[2] ?? m?.[3] ?? "";
  const icon = box === null || name === "" ? null : resolveIcon(name);
  if (icon === null || box === null) return null;
  const colour = COLOUR.exec(m?.[4] ?? "")?.[1] ?? "accent1";
  const stroke = /^[0-9a-f]{6}$/iu.test(colour) ? `#${colour}` : colour;
  const [w, h] = [Number(box[1]) * 72, Number(box[2]) * 72];
  return `drawing "${name}" · ${box[0]}: <svg viewBox="0 0 24 24" width="${w}" height="${h}"><desc>${name}</desc><path d="${iconPath(icon.name) ?? ""}" fill="none" stroke="${stroke}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
}

/** A fact with a colon after its name, `· crop: 10 0 10 0`, which else starts the line's words. */
const FACT_COLON = / · crop: (?=\S)/iu;

/** One line at the left edge, less its anchor, as the folder writes it; `places`: its layout's placeholders. */
function lineOf(s: string, places: readonly string[]): string {
  const md = MARKDOWN.exec(s);
  if (md !== null) {
    const [, alt = "", file = "", rest = ""] = md;
    const at = rest.replace(/^· /u, "").replace(/:\s*$/u, "");
    return `picture${alt.trim() === "" ? "" : ` · alt "${alt.replaceAll('"', "'")}"`}${at === "" ? "" : ` · ${at}`}: ${file}`;
  }
  if (!holdsBox(s)) return s.replace(FILE, "picture");
  const icon = iconLine(s);
  if (icon !== null) return icon;
  if (/^(?:picture|image|img|photo)/iu.test(s) && FACT_COLON.test(s)) return lineOf(s.replace(FACT_COLON, " · crop "), places);
  const [, words = "", rest = ""] = START.exec(s.replace(/^shape · /iu, "shape ")) ?? [];
  // `text` where the layout has a place for words is that place, by a common name of it (ao/deck new-lines.ts).
  const placed = places.includes(words.toLowerCase()) || (words.toLowerCase() === "text" && places.length > 1);
  const kind = words === "" || placed ? null : kindOf(words);
  if (kind === null || kind === words) return kind !== null && presetNamed(kind) !== null ? `${kind}${rest}` : s;
  // A name in quotes stays where the folder shows one, a picture's and a drawing's.
  return `${kind}${presetNamed(kind) === null ? s.slice(words.length) : rest}`;
}

/** A line that starts SVG: an element of it, and no words between angle brackets. */
const SVG = /^<(?:svg|g|rect|circle|ellipse|line|polyline|polygon|path|text|defs|symbol|use)\b/u;
const DRAWING = /^(?:\{\w+\} )?(?:drawing\b|[a-z][\w ]*: drawing\b)/iu;

/** The lines, SVG at the left edge that stands under no drawing's line put under one. */
function withDrawings(lines: readonly string[]): string[] {
  let under: "typed" | "own" | null = null;
  let open = false;
  return lines.map((l) => {
    if (under === "own" && (open || l.trimStart().startsWith("<"))) {
      open = open && !l.includes("</svg>");
      return `  ${l}`;
    }
    if (l.trim() === "" || /^\s/u.test(l)) return l;
    if (SVG.test(l) && under !== "typed") {
      under = "own";
      open = l.startsWith("<svg") && !l.includes("</svg>");
      return `drawing: ${l}`;
    }
    if (!l.startsWith("<")) under = DRAWING.test(l) ? "typed" : null;
    return l;
  });
}

const GROUP = /^group\b(?: ("[^"]*"))?/iu;
const depthOf = (l: string): number => (l.trim() === "" ? 1 : Math.floor((/^[ \t]*/u.exec(l)?.[0].replaceAll("\t", "  ").length ?? 0) / 2));

/** The lines, a new group's own left empty and the pieces under it each at the left edge; and the groups' places. `known`: the deck's own groups by name, whose lines typed again or copied are read with their anchors. */
function ungrouped(lines: readonly string[], known: ReadonlySet<string>): { readonly lines: string[]; readonly groups: number[] } {
  const out = [...lines];
  const groups: number[] = [];
  lines.forEach((l, k) => {
    const name = GROUP.exec(l);
    if (name === null || known.has(name[1] ?? "")) return;
    let end = k + 1;
    while (end < lines.length && depthOf(lines[end] ?? "") > 0) end++;
    const under = lines.slice(k + 1, end);
    if (!under.some((u) => depthOf(u) === 1 && holdsBox(u))) return;
    groups.push(k);
    out[k] = "";
    under.forEach((u, i) => (out[k + 1 + i] = depthOf(u) === 1 && /^\s*alt:/u.test(u) ? "" : u.replace(/^(?: {2}|\t)/u, "")));
  });
  return { lines: out, groups };
}

const UNGROUPED = "a save groups no new pieces: those under this line stand on the slide one by one, and a name or alt text of the group is none of theirs";

/**
 * The agent's files, each slide's new lines as the folder writes them, and the new groups read as their pieces. `there`:
 * whether a file of a name is there.
 */
export function peopleLines(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  there: (name: string) => boolean,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const deck = knownOf(base);
  const { anchors } = deck;
  const known = new Set(Object.values(base.files).flatMap((t) => [...t.matchAll(/\bgroup ("[^"]*")/gu)].map((m) => m[1] ?? "")));
  const noted: Noted[] = [];
  const read = [...files].map(([file, text]) => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [file, text] as const;
    const all = text.split("\n");
    const shown = new Set((base.files[file] ?? "").split("\n"));
    const head = all.find((l) => l.trim() !== "") ?? "";
    const places = base.layouts[(head.startsWith("#") ? headOf(head).layout : null) ?? ""] ?? [];
    const named = all.map((l, k) => {
      const notes = places.some((p) => /\bnotes$/iu.test(p)) ? null : notesLine(l);
      if (notes !== null) noted.push({ at: { file, line: k + 1 }, note: notesSaid(l) });
      return notes ?? (/^```\w*\s*$/u.test(l) ? "" : l);
    });
    const { lines, groups } = ungrouped(itemsKeyed(blocksTyped(named, places)), known);
    noted.push(...groups.map((k) => ({ at: { file, line: k + 1 }, note: UNGROUPED })));
    const now = withDrawings(groundRead(lines, headOf(base.files[file]?.split("\n", 1)[0] ?? "").background)).map((l) => {
      const [, name, rest = ""] = /^(?:\{([a-z0-9]+)\} )?([A-Za-z!].*)$/u.exec(l) ?? [];
      if (rest === "" || shown.has(l)) return l;
      if (name !== undefined && anchors?.has(name) !== false) return factsRead(`{${name}} ${fileLast(rest, there, false)}`);
      return factsRead(`${name === undefined ? "" : `{${name}} `}${lineOf(fileLast(boxTyped(rest), there, true), places)}`);
    });
    return [file, arrowsNamed(now.join("\n"), deck)] as const;
  });
  return { files: new Map(read), noted };
}
