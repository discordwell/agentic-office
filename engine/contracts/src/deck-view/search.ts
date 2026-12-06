// doc.search on a deck as the model reads it: a first line with the query and the exact total, the data notice, one
// line per hit with «» around the match, each matched piece whole with every bullet's anchor, what was not
// searched, and the END line.
import type { CallRenderer } from "@agentic-office/tools";
import type { DeckViewSwitches, PieceView } from "../deck/projection.ts";
import type { DeckSearchOutput } from "../deck/search.ts";
import type { SearchQuery } from "../tools/inputs.ts";
import { changedSinceLines } from "../view/lines.ts";
import { pieceBlock, piecesByAnchor, type Lines } from "./pa.ts";
import { fitToBudget } from "./read.ts";
import { DATA_NOTICE, plural, slidesWords } from "./words.ts";

const UNSEARCHED = {
  chart: [
    "chart's text, of a kind this version does not read",
    "charts' text, of a kind this version does not read",
  ],
  smartart: ["SmartArt diagram's text", "SmartArt diagrams' text"],
  ole: ["embedded object's text", "embedded objects' text"],
} as const;

function queryText(q: SearchQuery): string {
  if (q.regex !== undefined) return `regex /${q.regex}/`;
  if (q.style !== undefined) return `style "${q.style}"`;
  const flags = [q.exact === true ? "exact" : null, q.ignoreCase === true ? "any case" : null];
  const shown = flags.filter((f) => f !== null);
  return `"${q.text ?? ""}"${shown.length === 0 ? "" : ` (${shown.join(", ")})`}`;
}

/** Where a hit sits in its piece: "bullet 2 of 3", "paragraph 1 of 4", or nothing for a piece of one paragraph. */
function placeIn(piece: PieceView | undefined, anchor: string): string | null {
  for (const u of piece?.units ?? []) {
    const shown = u.paragraphs.filter((x) => x.text !== "");
    const k = shown.findIndex((x) => x.anchor === anchor);
    if (k < 0 || shown.length < 2) continue;
    return `${u.bullets === null ? "paragraph" : "bullet"} ${k + 1} of ${shown.length}`;
  }
  return null;
}

export function renderDeckSearch(
  s: DeckSearchOutput,
  arm: DeckViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  const pieces = piecesByAnchor(s.pieces);
  const l: Lines = { arm, places: s.header.places, pieces };
  const found = s.total === 0 ? "no matches" : plural(s.total, "match", "matches");
  const n = s.hits[0]?.slide.number;
  const scope =
    s.within === null
      ? "every slide, hidden slides, groups, tables, charts and notes"
      : `slide ${n === undefined ? "" : `${n} `}{${s.within}}`;
  const first = `SEARCH ${queryText(s.query)} in "${s.header.doc}" · draft ${s.header.draft} · ${found} · ${scope}`;
  const hits = s.hits.flatMap((h, i) => {
    const title = h.slide.title === null ? "untitled" : `"${h.slide.title}"`;
    const at = placeIn(pieces.get(h.piece), h.anchor);
    const line = [
      `{${h.anchor}} #${i + 1} of ${s.total}`,
      `slide ${h.slide.number} {${h.slide.anchor}} ${title}`,
      `${h.role} {${h.piece}}`,
      ...(at === null ? [] : [at]),
      `${h.before}«${h.match}»${h.after}`,
    ].join(" · ");
    const shownBefore = s.hits.slice(0, i).some((x) => x.piece === h.piece);
    const piece = pieces.get(h.piece);
    return [line, ...(piece === undefined || shownBefore ? [] : pieceBlock(piece, l, "  ", false))];
  });
  const notSearched = s.notSearched.map((u) => {
    const [one, many] = UNSEARCHED[u.construct];
    return `${u.count} ${u.count === 1 ? one : many} (${slidesWords(u.slides)})`;
  });
  const end = s.complete
    ? `END search · complete · ${s.hits.length} of ${s.total} · draft ${s.header.draft}`
    : `END search · ${s.hits.length} of ${s.total} shown · more: yes · next: ${r.call(
        "doc.search",
        {
          query: { ...s.query },
          ...(s.within === null ? {} : { within: s.within }),
          limit: Math.min(100, s.total),
        },
      )} · draft ${s.header.draft}`;
  return fitToBudget(
    [
      first,
      DATA_NOTICE,
      ...changedSinceLines(s.header.changedSinceBase),
      ...hits,
      ...(notSearched.length === 0 ? [] : [`not searched: ${notSearched.join("; ")}`]),
      end,
    ],
    budgetChars,
  );
}
