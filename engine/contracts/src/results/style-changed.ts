// The receipt's line on a style whose look a save changed: what changed, the paragraphs that follow, and those that
// keep a typeface or a size of their own, by place, so that whoever asked for one look can say or finish it.
import type { AnchorId } from "@agentic-office/types";
import type { KeptLook, ReceiptNote } from "../receipt-notes.ts";
import { plural } from "../view/lines.ts";
import type { ParaFacts } from "../para-facts.ts";

const fields = (p: ParaFacts): readonly (readonly [string, string])[] => [
  ["space before", `${p.spaceBefore} pt`],
  ["space after", `${p.spaceAfter} pt`],
  ["line spacing", p.lineSpacing],
  ["keep with next", p.keepWithNext ? "on" : "off"],
  ["alignment", p.align],
  ["border", p.border ?? "none"],
  ["shading", p.shade ?? "none"],
  ["page break before", p.pageBreak === true ? "on" : "off"],
  ["keep lines together", p.keepLines === true ? "on" : "off"],
];

/** "space after 0 pt → 8 pt, keep with next off → on": the facts that differ. */
function paraChanges(before: ParaFacts, after: ParaFacts): string {
  const now = fields(after);
  return fields(before)
    .flatMap(([words, was], k) => {
      const is = now[k]?.[1];
      return is === undefined || is === was ? [] : [`${words} ${was} → ${is}`];
    })
    .join(", ");
}

/** How many lines of one look are named, and how many letters of each. */
const NAMED = 3;
const LETTERS = 24;

const quoted = (text: string): string => {
  const letters = [...text];
  return `"${letters.length > LETTERS ? `${letters.slice(0, LETTERS - 1).join("").trimEnd()}…` : text}"`;
};

/** `lines` that keep one look, as "2 headings keep MS Gothic: {k3x9p2} "Fees", {m4q7r1} "Boats"". */
function keptText(lines: readonly KeptLook[]): string {
  const [first] = lines;
  if (first === undefined) return "";
  const words = first.table !== undefined ? "cell" : first.heading === true ? "heading" : "line";
  const where = first.table === undefined ? "" : ` of table {${first.table}}`;
  const names = lines.slice(0, NAMED).map((l) => `${l.table === undefined ? `{${l.anchor}} ` : ""}${quoted(l.text)}`);
  const more = lines.length > NAMED ? ` and ${lines.length - NAMED} more` : "";
  return `${plural(lines.length, words)}${where} keep${lines.length === 1 ? "s" : ""} ${first.look}: ${names.join(", ")}${more}`;
}

/** The lines that keep a look, each look's together, a table's cells and headings apart from other lines. */
function keptGroups(kept: readonly KeptLook[]): KeptLook[][] {
  const groups = new Map<string, KeptLook[]>();
  const kind = (l: KeptLook): AnchorId | "heading" | "line" => l.table ?? (l.heading === true ? "heading" : "line");
  for (const l of kept) {
    const key = `${kind(l)} ${l.look}`;
    groups.set(key, [...(groups.get(key) ?? []), l]);
  }
  return [...groups.values()];
}

/** What changed of a style and what follows it; `how`: what makes a line that keeps a look follow, where the reader edits. */
export function styleChangedText(n: Extract<ReceiptNote, { note: "style_changed" }>, how: string): string {
  const spacing = paraChanges(n.before, n.after);
  const changes = [
    ...(n.face === undefined ? [] : [`face ${n.face.before} → ${n.face.after}`]),
    ...(spacing === "" ? [] : [spacing]),
  ].join(", ");
  const body = `${plural(n.paragraphs, "paragraph")} in the body`;
  const some = n.paragraphs > 0 ? `${n.margins}` : plural(n.margins ?? 0, "paragraph");
  const margins = n.margins === undefined ? [] : [`${some} in the headers and footers`];
  const where = [...(n.paragraphs > 0 || n.margins === undefined ? [body] : []), ...margins];
  const follow = n.paragraphs + (n.margins ?? 0) === 1 ? "follows" : "follow";
  const lines = (n.kept ?? []).filter((l) => l.numbers !== true);
  const kept = keptGroups(lines).map(keptText).join("; ");
  const numbers = (n.kept ?? [])
    .filter((l) => l.numbers === true)
    .map((l) => `. The numbers of the list from {${l.anchor}} ${quoted(l.text)} on keep ${l.look}, which is changed in Word alone`)
    .join("");
  const own =
    kept !== "" || numbers !== ""
      ? `${kept === "" ? "" : `, but ${kept}. ${how}`}${numbers}`
      : n.own !== undefined && n.own > 0
        ? `, except the ${plural(n.own, "paragraph")} that set a font or size of their own`
        : n.face === undefined
          ? ", except where one sets its own"
          : "";
  const along = n.along === true ? "; the words that had its old look written on them follow by tracked changes" : "";
  const untracked =
    n.direct === true ? "" : `. Word has no tracked form for a style, so this was written directly${along}`;
  const follows =
    n.paragraphs + (n.margins ?? 0) === 0
      ? "no line has this style, so its look shows once one takes it"
      : `its ${where.join(" and ")} ${follow}${own}`;
  return `note: style "${n.style}": ${changes}; ${follows}${untracked}`;
}
