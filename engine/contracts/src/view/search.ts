// doc.search as the model reads it: one line per hit with «» around the match, the full text of every matched
// block, the opaque units it could not search, and the END line. Under a tight budget the block lines go first,
// then hits from the end, and the END line says how many were shown.
import type { CallRenderer } from "@agentic-office/tools";
import { lineText } from "../marks/line.ts";
import type { TextBlock } from "../projection.ts";
import type { SearchHit, SearchOutput, SearchQuery } from "../tools/index.ts";
import { headerLines, metaItems, plural, underLines } from "./lines.ts";
import { storyAt } from "./places.ts";

const UNIT_NAMES = {
  textbox: ["text box", "text boxes"],
  "drawing.floating": ["floating picture", "floating pictures"],
  "control.block": ["block content control", "block content controls"],
} as const;

/** A cell's text as a hit names its row or column: ` ("Commercial")`, cut at 40 characters, or nothing. */
function named(text: string | undefined): string {
  if (text === undefined || text === "") return "";
  return ` ("${text.length > 40 ? `${text.slice(0, 40)}…` : text}")`;
}

/** The part a hit is in, when it is not the body: a comment by its author and thread, else the story. */
function partOf(h: SearchHit): string {
  const c = h.comment;
  if (c !== undefined)
    return `in the ${c.reply ? "reply" : "comment"} by ${c.author === "" ? "no author" : c.author}${c.on === null ? "" : ` on {${c.on}}`}`;
  return h.scope === "body" ? "" : `in ${storyAt(h.scope, h.shows)}, `;
}

function where(h: SearchHit, block: TextBlock | undefined): string {
  if (h.comment !== undefined) return partOf(h);
  const place = h.place;
  const at = `${partOf(h)}${place.under === null ? `block ${place.nth}` : `under "${place.under}"`}`;
  const cell = block?.inCell;
  return cell === undefined || cell === null
    ? at
    : `${at}, table row ${cell.row}${named(h.names?.row)}, column ${cell.column}${named(h.names?.column)}`;
}

/** A hit numbered across the result, then which occurrence of its block it is, which doc.edit's occurrence takes. */
function hitLine(h: SearchHit, n: number, total: number, block: TextBlock | undefined): string {
  const { before, match, after } = h.marked ?? h;
  return `{${h.anchor}} #${n} of ${total} · ${h.occurrence} of ${h.of} in the block · ${where(h, block)} · ${before}«${match}»${after}`;
}

function blockLine(b: TextBlock): string {
  const meta = metaItems(b, true);
  if (b.inCell !== null) meta[0] = `${b.style} cell`;
  return `{${b.anchor}} [${meta.join(" · ")}] ${lineText(b)}`;
}

export function notSearchedLine(s: SearchOutput): string | null {
  if (s.notSearched.length === 0) return null;
  const items = s.notSearched.map((u) => {
    const [one, many] = UNIT_NAMES[u.construct];
    return plural(u.count, one, many);
  });
  return `not searched: the text of ${items.join(", ")}`;
}

/** The query as the first line names it: "$7.25", regex /fee \d+/, or style "Heading 1". */
function queryText(q: SearchQuery): string {
  if (q.regex !== undefined) return `regex /${q.regex}/`;
  if (q.style !== undefined) return `style "${q.style}"`;
  const flags = [q.exact === true ? "exact" : null, q.ignoreCase === true ? "any case" : null];
  const shown = flags.filter((f) => f !== null);
  return `"${q.text ?? ""}"${shown.length === 0 ? "" : ` (${shown.join(", ")})`}`;
}

function firstLine(s: SearchOutput, hits: number): string {
  const blocks = new Set(s.hits.slice(0, hits).map((h) => h.anchor)).size;
  const found =
    s.total === 0
      ? "no matches"
      : `${plural(s.total, "match", "matches")} in ${plural(blocks, "block")}`;
  const scope = s.within === null ? "every text part" : `the section under {${s.within}}`;
  return `SEARCH ${queryText(s.query)} in "${s.header.doc}" · draft ${s.header.draft} · ${found} · ${scope}`;
}

function endLine(s: SearchOutput, hits: number): string {
  const counted = `${hits} of ${plural(s.total, "match", "matches")}`;
  const state =
    s.complete && hits === s.hits.length
      ? `complete · ${counted}`
      : `not complete: ${counted} shown · narrow the query with within, or raise limit`;
  return `END search · ${state} · draft ${s.header.draft}`;
}

export function renderSearch(s: SearchOutput, budgetChars: number, _r: CallRenderer): string {
  const byAnchor = new Map(s.blocks.map((b) => [b.anchor, b]));
  const hitLines = s.hits.map((h, i) => hitLine(h, i + 1, s.total, byAnchor.get(h.anchor)));
  const blockText = s.blocks.flatMap((b) => [blockLine(b), ...underLines(b).map((u) => `  ${u}`)]);
  const unsearched = notSearchedLine(s);
  const tail = unsearched === null ? [] : [unsearched];
  const compose = (hits: number, blocks: number): string[] => [
    firstLine(s, hits),
    ...headerLines(s.header),
    ...hitLines.slice(0, hits),
    ...(blocks > 0 ? ["blocks:", ...blockText.slice(0, blocks)] : []),
    ...tail,
    endLine(s, hits),
  ];
  let hits = hitLines.length;
  let blocks = blockText.length;
  const size = (): number => compose(hits, blocks).join("\n").length;
  while (blocks > 0 && size() > budgetChars) blocks--;
  while (hits > 0 && size() > budgetChars) hits--;
  return compose(hits, blocks).join("\n");
}
