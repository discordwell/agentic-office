// A refused call's reason in the folder's words: the engine's reason less the sentences that name a typed tool, with
// what to write in the folder where known, and a connector's join named from the line that moved the piece.
import type { Refused, RefusalReason } from "@agentic-office/contracts";
import { renderRefusal } from "@agentic-office/contracts/results";
import { q, type Change } from "./change.ts";
import type { DeckTool, DeckTurn } from "./engine.ts";

/** What the folder writes instead, where the engine's reason names a tool's call. */
const INSTEAD: readonly (readonly [RegExp, string])[] = [
  [
    /marks it is given differ/u,
    "a line's **…** and *…* are its words' bold and italic: put them at a word's ends",
  ],
  [
    /^outside_group_box/u,
    "a member stays inside its group's box: keep it inside, or add a piece to a row of members with a new line among them (the row keeps its span); moving or sizing the group's line moves and scales every member with it",
  ],
  [/^expected_text_mismatch/u, "the file holds other words there than the folder showed"],
  [
    /through merged table cells/u,
    "add or move a row or column before or after the cells a merge spans, not between them; a row or column that holds merged cells stays",
  ],
  [
    /^markup_in_text/u,
    "its words hold a tag in angle brackets other than the marks <u>, <sup> and <sub>, which a slide's text does not carry: write the words without it",
  ],
  [
    /^ambiguous_occurrence/u,
    "the words occur more than once in this piece, counting its text the folder does not show, so the save cannot tell which to change",
  ],
];

/** A sentence that names a typed tool or its call, which a folder's user has neither of. */
const TOOL_WORDS = /\b(?:deck|doc|sheet|pdf)_[a-z]+\b|\bSend match text only\b/u;

/**
 * The engine's reason in the folder's words: the lines after its head, up to the call it would send instead, the
 * turn's ledger and the END line, which name the typed tools, less any other sentence that names one; then what to
 * write in the folder, where known.
 */
export function reasonOf(t: DeckTurn, tool: DeckTool | "deck.read", r: Refused): string {
  if (r.reason.code === "alt_text_needed")
    return `{${r.reason.anchor}} keeps its alt text, ${q(r.reason.oldAlt)}: a save changes one and takes none away, as it is all a viewer who cannot see the piece has of it. Write what it shows on its \`alt:\` line`;
  const lines = renderRefusal(r, tool, 4_000, t.render).split("\n").slice(1);
  const kept: string[] = [];
  for (const l of lines) {
    if (/^\s*(?:next:|turn so far|END\b|Send instead|displaced|changed since)/u.test(l)) break;
    kept.push(l.split(/ Send instead:| next: /u)[0] ?? "");
  }
  const why = kept
    .join(" ")
    .replace(/\s+/gu, " ")
    .replace(/\bitem \d+ of the call\b/gu, "the line")
    .replace(
      /doc\.format changes the marks of words that stay/gu,
      "a save sets no marks on part of a word",
    )
    // A typed call's input paths name nothing in the folder: the line is the input.
    .replace(/^invalid_input: \d+ problems? with the input\.\s*/u, "")
    .replace(/\bops\[\d+\](?:\.[\w[\]]+)*: /gu, "")
    .split(/(?<=\.) /u)
    .filter((s) => !TOOL_WORDS.test(s))
    .join(" ")
    .trim();
  const instead = INSTEAD.find(([re]) => re.test(why))?.[1];
  // A reason all in the typed calls' words still says what refused it.
  if (why === "") return r.reason.code.replaceAll("_", " ");
  // The engine's code, which heads its reason, is a word of the typed calls: the folder's reason is the words after it.
  const words = why.replace(/^[a-z][a-z0-9]*(?:_[a-z0-9]+)+: /u, "");
  return instead === undefined ? words : `${words.replace(/\.$/u, "")}; ${instead}`;
}

/**
 * A move or size a connector's join refuses, in the folder's words: the piece its line moved, what joins it, and the
 * box to write back. Each line's move goes as a call of its own, and a join moves only when every piece it joins and
 * the connector move as one, so no save moves a joined piece or a connector by its line.
 */
export function joinedWhy(r: Extract<RefusalReason, { code: "connected_piece" }>, c: Change): string {
  const moved = c.anchors[0] ?? "";
  const joins = r.connectors.map(String);
  const list = joins.map((a) => `{${a}}`).join(", ");
  const what = joins.includes(moved)
    ? `{${moved}} is a connector, glued at its ends to the pieces it joins`
    : r.anchor === moved
      ? `{${moved}} is joined by ${joins.length === 1 ? "connector" : "connectors"} ${list}`
      : joins.includes(r.anchor)
        ? `{${moved}} is joined by connector {${r.anchor}}`
        : `{${moved}} is joined to {${r.anchor}} by a connector`;
  const back = c.was === undefined || c.was === "" ? "its line's box as it was" : `\`${c.was}\``;
  return `${what}, and a save moves or sizes no connector nor a piece one joins, as the join would break: write ${back} back on its line, where the file keeps it`;
}
