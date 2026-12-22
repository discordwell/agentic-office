// ao save's receipt: what the save did that no line asked for, then what changed in the reader's words, as many as it
// counts, each line that could not be written with what to write instead, the page notes new with this save, and one
// line of what is proven unchanged; about 600 characters for a small edit. What no line asked for is said whatever the
// count, in an applied or a partial save: a note on its own line, or a change line that says it, never folded.
import type { ReceiptNote } from "@agentic-office/contracts";
import {
  folderLookText,
  otherNoteText,
  passageLanguageText,
  styleLinesBackText,
  TABLE_FACE_KEPT,
  unchangedText,
  type ChangeLine,
  type FolderNote,
  type FolderProblem,
  type KeptRows,
  type LineAt,
  type SaveReport,
  type Unshown,
} from "@agentic-office/contracts/folder";
import { commentTakenText, threadMovedText, writtenAs } from "@agentic-office/contracts/results";
import { plural } from "@agentic-office/contracts/view";
import { folderReason } from "./refusal.ts";
import { numbersMoved, saidOnce, where } from "./taken.ts";
import { heldLines, movedApart, placed, restored, type LineOfAnchor } from "./held-lines.ts";
import type { NowOf } from "./lines-now.ts";
import { ownHow, ownText, type OwnMarks } from "./own-pending.ts";
import { movedOff, type MovedOff } from "./split-lines.ts";
import type { ReviewCount } from "./track.ts";
import { asItem } from "../folder/results/item-words.ts";

export type { LineOfAnchor } from "./held-lines.ts";

/** A quoted text is cut to this many characters, so a small edit's receipt stays near 600. */
const QUOTE = 72;
/** At most this many changes, and as many refused lines, are listed; the rest are counted. */
const SHOWN = 12;

const cut = (t: string): string => (t.length <= QUOTE ? t : `${t.slice(0, QUOTE - 1).trimEnd()}…`);
const quoted = (t: string): string => `"${cut(t)}"`;
/** A whole paragraph's words, quoted; one with none by what it is. */
const paragraph = (t: string): string => (t === "" ? "an empty line" : quoted(t));
const lineRef = (at: LineAt): string => `${at.file} line ${at.line}`;

const OURS: readonly (readonly [RegExp, string])[] = [
  [/,? and name it in notDone/gu, ""],
  [/, or send outcome "no_change" or "declined"/gu, ""],
  [
    /end the turn with doc_save, outcome "declined", why "not_possible_with_tools", and in text what you tell the user/gu,
    "write the line another way, or tell the user it could not be saved",
  ],
  [/call doc_save again/gu, "run ao save again"],
  [/doc_save/gu, "ao save"],
  [/a line ao wrote/gu, "a line the file holds"],
  [/a fault of ao's|ao's checks/gu, "the save's check"],
];
export const inOurWords = (text: string): string =>
  OURS.reduce((t, [from, to]) => t.replace(from, to), text);

/**
 * A moved line: the insert that copies the block a delete of this save took (diff/walk.ts keptFrom); a text line whose
 * last words moved to the new lines after it (split-lines.ts).
 */
type Shown =
  | ChangeLine
  | (Extract<ChangeLine, { k: "text" }> & { readonly movedOff: MovedOff })
  | {
      readonly k: "moved";
      readonly at: LineAt;
      readonly from: number;
      readonly was: string;
      readonly text: string;
      /** What it prints before its words now (ChangeLine inserted). */
      readonly item?: string;
    };

/**
 * Each move as one line, where the insert of a line the diff moved stands: the delete of its block goes. A line that
 * deletes an object, such as a note mark, comes first.
 */
function withMoves(lines: readonly ChangeLine[], notes: readonly FolderNote[]): Shown[] {
  const at = (x: LineAt): string => `${x.file}:${x.line}`;
  const movedAt = new Set(
    notes.flatMap((n) => (n.note === "moved_as_delete_insert" ? [at(n.at)] : [])),
  );
  const gone = new Map(lines.flatMap((c) => (c.k === "deleted" ? [[c.anchor, c] as const] : [])));
  const moved = new Set<string>();
  const shown = lines.map((c): Shown => {
    const d =
      c.k === "inserted" && c.like !== null && movedAt.has(at(c.at)) ? gone.get(c.like) : undefined;
    if (c.k !== "inserted" || d === undefined || moved.has(d.anchor)) return c;
    moved.add(d.anchor);
    const item = c.item === undefined ? {} : { item: c.item };
    return { k: "moved", at: c.at, from: d.at.line, was: d.text, text: c.text, ...item };
  });
  const kept = shown
    .filter((c) => c.k !== "deleted" || !moved.has(c.anchor))
    .map((c, i, all): Shown => {
      const off = c.k === "text" ? movedOff(c, all.slice(i + 1)) : null;
      return off === null || c.k !== "text" ? c : { ...c, movedOff: off };
    });
  const objects = (c: Shown): boolean =>
    (c.k === "deleted" || c.k === "text") && c.objects.length > 0;
  return [...kept.filter(objects), ...kept.filter((c) => !objects(c))];
}

/** The captions the save kept with their tables (diff/captions.ts), said in one line in place of a line each. */
function captionsKept(
  lines: readonly Shown[],
  notes: readonly FolderNote[],
): { readonly lines: Shown[]; readonly said: string[] } {
  const written = new Set(lines.map((c) => lineRef(c.at)));
  const kept = notes.flatMap((n) =>
    n.note === "caption_kept" && written.has(lineRef(n.at)) ? [n.at] : [],
  );
  const where = new Set(kept.map(lineRef));
  return {
    lines: lines.filter((c) => !where.has(lineRef(c.at))),
    said:
      kept.length === 0
        ? []
        : [
            `- note: kept with the table below it, as Word keeps a caption: ${kept.map(lineRef).join(", ")}`,
          ],
  };
}

/** What each rule of a table's keeps did, as the note says it of one table or of each. */
const ROWS_KEPT: { readonly [K in KeptRows["how"]]: string } = {
  kept: "now keeps its last two rows together, so no page starts with its last row alone; take [last rows kept] or [kept on one page] off its line to undo it.",
  freed:
    "no longer keeps its last two rows together: an earlier save had kept them so for the row now deleted, and left there it would hold the row now last to the line after the table; [last rows kept] on its line keeps them.",
  held: "still keeps as its line says, [last rows kept] or [kept on one page], with the rows it has now.",
};

/**
 * The tables whose rows' keeps the save set by its own rule (diff/table-keep.ts), in one line a rule: no line of the
 * agent's asked it, and its line now shows the keep, which the agent may take off.
 */
function rowsKept(r: Exclude<SaveReport, { outcome: "refused" }>, lineOf: LineOfAnchor): string[] {
  return (["kept", "freed", "held"] as const).flatMap((how) => {
    const at = (r.kept ?? []).flatMap((k) => {
      const line = k.how === how ? lineOf(k.table) : null;
      return line === null ? [] : [lineRef(line)];
    });
    if (at.length === 0) return [];
    return [
      `- note: ${at.join(", ")}: ${at.length === 1 ? "the table" : "each table"} ${ROWS_KEPT[how]}`,
    ];
  });
}

/** The table lines whose font words a save read and left as their cells have them, in one line. */
function facesKept(notes: readonly FolderNote[]): string[] {
  const at = notes.flatMap((n) => (n.note === "table_face_kept" ? [lineRef(n.at)] : []));
  return at.length === 0 ? [] : [`- note: ${at.join(", ")}: ${TABLE_FACE_KEPT}`];
}

/**
 * A note in ao's words: an emptied paragraph says the reason that holds wherever it is; fields left with old numbers
 * leave out the table of contents, which ao's save brings to the headings after (its own line says so), or which the
 * guide says it leaves as it is; a comment's range taken in to a kept word, or a comment taken with its words, names
 * the line that lists the comment, or where that line was, as a deleted line's change line does.
 */
function noteText(n: ReceiptNote, lineOf: LineOfAnchor, wasOf: LineOfAnchor): string | null {
  if (n.note === "paragraph_emptied")
    return `note: {${n.anchor}} was emptied, not deleted: it ends its part of the document, which always ends with a paragraph`;
  if (n.note === "thread_moved") {
    const at = lineOf(n.anchor);
    const quote = n.quote === undefined ? {} : { quote: cut(n.quote) };
    return threadMovedText({ ...n, ...quote }, at === null ? `{${n.anchor}}` : lineRef(at));
  }
  if (n.note === "comment_taken") {
    const at = lineOf(n.anchor);
    const was = at === null ? wasOf(n.anchor) : null;
    const where =
      at !== null
        ? lineRef(at)
        : was !== null
          ? `${was.file}, was line ${was.line}`
          : `{${n.anchor}}`;
    return commentTakenText({ ...n, words: cut(n.words) }, where);
  }
  if (n.note !== "fields_left") return folderLookText(n);
  const fields = n.fields.filter((f) => f !== "the table of contents");
  return fields.length === 0 ? null : folderLookText({ ...n, fields });
}

/** The notes on styles.md's lines that ao writes itself, which no edit changes. */
const OWN_LINES = ["by_hand_kept", "own_line_kept", "table_line_kept"] as const;

/** The folder's notes of what a save did to lines that no line asked for, and no other line of the receipt says. */
const UNSAID = [
  "line_apart",
  "past_object",
  "read_only_restored",
  "last_kept",
  "end_kept",
  ...OWN_LINES,
  "properties_back",
  "link_reads_other",
  "guidance_colour",
  "row_from_line",
  "header_row_gone",
  "label_dropped",
  "label_left_out",
  "list_tag_read",
  "table_replaced",
  "table_look_unset",
  "table_apart",
  "table_last",
  "apart_kept",
] as const;

/** One line for each kind of those notes, naming its lines; a moved line's is tracked only in a tracked save. */
const unsaidLines = (notes: readonly FolderNote[], tracked: boolean): string[] =>
  UNSAID.flatMap((kind) => {
    const ats = notes.flatMap((n) => (n.note === kind ? [n.at] : []));
    const how = kind === "row_from_line" && tracked ? ", each tracked as such" : "";
    return ats.length === 0 ? [] : [`- note: ${where(ats)}: ${otherNoteText(kind)}${how}`];
  });

/** The styles.md lines of styles that were taken out and are written again. */
function linesBack(notes: readonly FolderNote[]): string[] {
  const styles = notes.flatMap((n) => (n.note === "style_line_back" ? [n.style] : []));
  return styles.length === 0 ? [] : [`- note: styles.md: ${styleLinesBackText([...new Set(styles)])}`];
}

/** The lines typed in another language than the document's and marked in it, one line a language. */
function passagesMarked(notes: readonly FolderNote[]): string[] {
  const marked = notes.flatMap((n) => (n.note === "passage_language" ? [n] : []));
  return [...new Map(marked.map((n) => [n.language, n.document]))].map(
    ([language, document]) =>
      `- note: ${where(marked.filter((n) => n.language === language).map((n) => n.at))}: ${passageLanguageText(language, document)}`,
  );
}

/** What each cell's look is that went with its new words, or did not, one line for the cells of which it says the same. */
function statesSaid(notes: readonly FolderNote[]): string[] {
  const looks = notes.flatMap((n) => (n.note === "state_look" ? [n] : []));
  return [...new Set(looks.map((n) => n.said))].map(
    (said) => `- note: ${where(looks.filter((n) => n.said === said).map((n) => n.at))}: ${said}`,
  );
}

/**
 * The plain quotes, apostrophes, spaces and dots the agent typed in kept words where the file has a curly, no-break or
 * one-character form, which stays as the file has it (diff/lookalike.ts): named, as no other line says it.
 */
function lookalikesKept(notes: readonly FolderNote[]): string[] {
  const kept = notes.flatMap((n) => (n.note === "folded" && n.tabs !== true ? [n] : []));
  const count = kept.reduce((s, n) => s + n.count, 0);
  const kinds = [...new Set(kept.flatMap((n) => n.kinds))].sort();
  return count === 0
    ? []
    : [
        `- note: ${where(kept.map((n) => n.at))}: ${plural(count, "plain character")} typed for the file's own ${kinds.join(", ")} kept as the file has ${count === 1 ? "it" : "them"}: to change one, write the character itself, as ’ or ⍽`,
      ];
}

/**
 * Each existing comment the save left on deleted words only, on a line of its own: Word shows it once the change is
 * decided, or once a reply takes in the kept words beside them (core/comments/visible.ts); the save does not move it.
 */
const unshownLines = (unshown: readonly Unshown[]): string[] =>
  unshown.map((u) => {
    const reply = `↳ reply #${/#(\S+)/u.exec(u.comment)?.[1] ?? "N"}: your reply`;
    // The quote is cut, not the comment's number and author before it.
    const on = /^(.*? on ")([\s\S]*)"$/u.exec(u.comment);
    const comment = on === null ? cut(u.comment) : `${on[1] ?? ""}${cut(on[2] ?? "")}"`;
    return `- note: ${lineRef(u.at)}: ${comment} is now on deleted words only: Word does not show it until the change is decided. To show it now, reply to it (${reply}), which takes in the kept words beside them`;
  });

/** The notes of what no line asked for, each once: empty lines that went are counted together. */
function noteLines(
  looks: readonly ReceiptNote[],
  lineOf: LineOfAnchor,
  wasOf: LineOfAnchor,
): string[] {
  const count = looks.reduce((k, n) => k + (n.note === "spacers_removed" ? n.count : 0), 0);
  const first = looks.find((n) => n.note === "spacers_removed");
  const merged = looks.flatMap((n): ReceiptNote[] => {
    if (n.note !== "spacers_removed") return [n];
    return n === first ? [{ ...n, count }] : [];
  });
  return [
    ...new Set(
      merged.flatMap((n) => {
        const text = noteText(n, lineOf, wasOf);
        return text === null ? [] : [`- ${text}`];
      }),
    ),
  ];
}

/**
 * A span's words before and now, both cut from a little before where they part when they open alike past what a
 * quote shows; words added beside none, as in an empty cell, as added.
 */
function parted(was: string, now: string): string {
  if (was === "") return `added ${quoted(now)}`;
  let p = 0;
  while (p < was.length && p < now.length && was[p] === now[p]) p++;
  const from = p < QUOTE - 12 ? 0 : was.lastIndexOf(" ", p - 24) + 1;
  const lead = from > 0 ? "…" : "";
  return `${quoted(`${lead}${was.slice(from)}`)} → ${quoted(`${lead}${now.slice(from)}`)}`;
}

const newLines = (m: MovedOff): string =>
  m.to === m.through ? `new line ${m.to}` : `new lines ${m.to} to ${m.through}`;

function changeText(c: Shown): string {
  if (c.k === "text") {
    const under = c.where !== null && "under" in c.where ? ` under "${cut(c.where.under)}"` : "";
    const off = "movedOff" in c ? c.movedOff : null;
    const spans = [
      ...(off === null ? c.spans : c.spans.slice(0, -1)).map((x) =>
        x.whole === true
          ? `struck ${quoted(x.was)} and typed ${quoted(x.now)}, whole: one deletion and one insertion`
          : parted(x.was, x.now),
      ),
      ...(off === null ? [] : [`moved ${quoted(off.words)} to ${newLines(off)}`]),
    ].join(", ");
    const gone = c.objects.length === 0 ? "" : ` (deleted ${c.objects.join(", ")})`;
    return `${lineRef(c.at)}${under}: ${spans}${c.made === undefined ? "" : ` ${c.made}`}${gone}`;
  }
  if (c.k === "deleted") {
    const gone = c.objects.length === 0 ? "" : `, and with it ${c.objects.join(", ")}`;
    const kept =
      c.emptied === true
        ? `, its empty paragraph kept${c.unlisted === true ? " with no bullet or number" : ""}, as Word ends the body, a cell and a note with one`
        : "";
    return `${c.at.file}, was line ${c.at.line}: deleted ${paragraph(c.text)}${gone}${kept}`;
  }
  if (c.k === "moved") {
    const now = c.text === c.was ? "" : `, now ${quoted(c.text)}`;
    return `${lineRef(c.at)}: moved ${paragraph(c.was)} here from line ${c.from}${asItem(c.item)}${now}`;
  }
  if (c.k === "inserted") {
    const looks = [
      ...(c.item === undefined ? [] : [c.item]),
      ...(c.style === null ? [] : [c.style]),
      ...(c.own ?? lookSaid(c.look)),
      ...(c.language === undefined ? [] : [`lang ${c.language}`]),
    ];
    const what = c.text === "" ? "new empty line" : `new line ${quoted(c.text)}`;
    return `${lineRef(c.at)}: ${what}${looks.length === 0 ? "" : ` (${looks.join(" · ")})`}`;
  }
  return `${lineRef(c.at)}: ${c.words}`;
}

const SIZE = /^\d+(?:\.\d+)? pt$/u;
const SPACING =
  /^(?:left|right|first|hanging|line|colour)\b|before$|after$|aligned$|^centered$|^justified$/u;

/** The look a new line was given in the folder's words: its font with its size, then the rest. */
function lookSaid(look: readonly string[]): string[] {
  const size = look.find((w) => SIZE.test(w));
  const font = look.find((w) => !SIZE.test(w) && !SPACING.test(w));
  const face = font === undefined ? size : size === undefined ? font : `${font} ${size}`;
  const rest = look.filter((w) => w !== size && w !== font);
  return [...(face === undefined ? [] : [face]), ...rest];
}

const listed = <T>(items: readonly T[], text: (x: T) => string, what: string): string[] => [
  ...items.slice(0, SHOWN).map((x) => `- ${text(x)}`),
  ...(items.length > SHOWN ? [`- and ${plural(items.length - SHOWN, what)} more`] : []),
];

/** A change line that says what the save did and no line asked: a table it widened, a paragraph it kept empty. */
const unasked = (c: Shown): boolean =>
  (c.k === "op" && c.unasked === true) || (c.k === "deleted" && c.emptied === true);

/** A save with nothing to write, of edits the file already holds. */
export const NONE_NEEDED = "no change was needed, since your edits are already as the file has them";

/** Why a save that read every edit wrote nothing. */
function noneNeeded(notes: readonly FolderNote[]): string {
  if (notes.some((n) => n.note === "label_left_out"))
    return "nothing was written, since an item whose number is left out keeps it (below)";
  if (notes.some((n) => n.note === "style_line_back" || n.note === "properties_back"))
    return "nothing was written, since the lines you took out of styles.md show what the file still has (below)";
  return notes.some((n) => (OWN_LINES as readonly string[]).includes(n.note))
    ? "nothing was written, since ao writes the lines you edited itself (below)"
    : NONE_NEEDED;
}

/** The first SHOWN change lines of what was asked, and every line of what no line asked; the rest counted. */
function changeLines(lines: readonly Shown[], own: OwnMarks): string[] {
  let asked = 0;
  const out: string[] = [];
  for (const c of lines) if (unasked(c) || asked++ < SHOWN) out.push(`- ${changeText(c)}${ownText(own(c))}`);
  const more = lines.length - out.length;
  return more === 0 ? out : [...out, `- and ${plural(more, "change")} more`];
}

/** What a problem says in the folder's words; null for one that is no fault, a line already as asked. */
const problemText = (p: FolderProblem): string | null =>
  p.code === "core" && p.reason !== null ? folderReason(p.reason) : inOurWords(p.said);

/** Each refused line once, with every reason it has and the line to write. */
function refusedLines(problems: readonly FolderProblem[], lineOf: LineOfAnchor): string[] {
  const byLine = new Map<string, { at: LineAt | null; said: string[]; instead: string | null }>();
  for (const p of problems) {
    const text = problemText(p);
    if (text === null) continue;
    const at = placed(p, lineOf);
    const key = at === null ? "" : `${at.file}\u0000${at.line}`;
    const g = byLine.get(key) ?? { at, said: [], instead: null };
    if (!g.said.includes(text)) g.said.push(text);
    g.instead ??= p.instead;
    byLine.set(key, g);
  }
  return listed(
    [...byLine.values()],
    (g) => {
      const said = g.said.join(" ");
      const head = g.at === null ? said : `${lineRef(g.at)}: ${said}`;
      return g.instead === null ? head : `${head}\n  write instead: ${g.instead}`;
    },
    "line",
  );
}

type Left = Extract<FolderNote, { readonly note: "left_pointing" }>;

/** "its ⟦field REF⟧ points", "2 ⟦field REF⟧ on it point". */
const fieldsOn = (n: Left): string =>
  n.count === 1 ? `its ⟦field ${n.what}⟧ points` : `${n.count} ⟦field ${n.what}⟧ on it point`;
const INSTEAD = "write the words it should show in its place, or delete it";

const PRINTS: { readonly [K in Left["what"]]: (n: Left) => string } = {
  contents: (n) =>
    `the table of contents lists ${n.count === n.of ? plural(n.count, "heading") : `${n.count} of its ${n.of} headings`} this save took out, and Word prints "Error! Bookmark not defined." in each: delete its line, and each line after it that holds ⟦field TOC⟧${n.count === n.of ? "" : ", or tell the user to update the table in Word"}.`,
  REF: (n) =>
    `${fieldsOn(n)} at what this save took out, and Word prints "Error! Reference source not found." there: ${INSTEAD}.`,
  PAGEREF: (n) =>
    `${fieldsOn(n)} at what this save took out, and Word prints "Error! Bookmark not defined." there: ${INSTEAD}.`,
  NOTEREF: (n) =>
    `${fieldsOn(n)} at a note this save took out, and Word prints an error there: ${INSTEAD}.`,
  section: () =>
    "its section break leaves a section with nothing in it, which Word prints as a blank page: delete its line.",
  page: () =>
    "its ⟦page break⟧ starts a page with nothing on it, which Word prints blank: delete the page break.",
};

/** The lines this save left pointing at nothing, each where it is now and what to write to clear it. */
function pointingLines(notes: readonly FolderNote[], lineOf: LineOfAnchor): string[] {
  const left = notes.flatMap((n) => (n.note === "left_pointing" ? [n] : []));
  if (left.length === 0) return [];
  return [
    "Left pointing at nothing by this save:",
    ...left.map((n) => `- ${lineRef(lineOf(n.anchor) ?? n.at)}: ${PRINTS[n.what](n)}`),
  ];
}

/**
 * What the file's own checks found in what the save wrote, which no line could hold back: each on its line where it
 * names a block, so a save that exits 1 says what it found and where.
 */
export function uncheckedLines(
  unconfirmed: readonly { readonly text: string }[],
  lineOf: LineOfAnchor,
): string[] {
  if (unconfirmed.length === 0) return [];
  const placed = (text: string): string => {
    const m = /^\{([0-9a-z]{6})\}: /u.exec(text);
    const at = m === null ? null : lineOf(m[1] ?? "");
    const said = inOurWords(text).replaceAll("your tracked changes", "this save's tracked changes");
    return at === null ? said : `${lineRef(at)}: ${said.slice(m?.[0].length ?? 0)}`;
  };
  return [
    "Written, though the file's own check fails on it: ao undo takes this save back; then write those lines another way.",
    ...listed(unconfirmed, (u) => placed(u.text), "check"),
  ];
}

function pageLines(pages: readonly string[] | undefined): string[] {
  if (pages === undefined || pages.length === 0) return [];
  return ["New page notes (pages.md):", ...pages.map((p) => `- ${p}`)];
}

/** At most this many authors of the file's tracked changes are named; the rest are counted. */
const AUTHORS = 3;

/** Whose the counted changes are: " by A", ", all by A" after two kinds, or "; 2 by A, 1 by B", the most first. */
function whose(authors: ReadonlyMap<string, number>, kinds: number): string {
  const by = [...authors]
    .sort((a, b) => b[1] - a[1])
    .map(([who, n]) => ({ n, who: who === "" ? "no name" : who }));
  const [one] = by;
  if (one !== undefined && by.length === 1) return `${kinds > 1 ? ", all" : ""} by ${one.who}`;
  const rest = by.slice(AUTHORS);
  const more = rest.reduce((sum, x) => sum + x.n, 0);
  return `; ${[
    ...by.slice(0, AUTHORS).map((x) => `${x.n} by ${x.who}`),
    ...(rest.length === 0 ? [] : [`${more} by ${plural(rest.length, "other")}`]),
  ].join(", ")}`;
}

/**
 * The saved file's tracked changes and comments as the file holds them, which a count in the reply quotes: the
 * receipt's changes are changed lines, not those. Whose they are is said too: a change that was there before the
 * session is another person's to answer for.
 */
function countLines(c: ReviewCount | null): string[] {
  if (c === null) return [];
  const kinds = [
    c.insertions > 0 ? plural(c.insertions, "insertion") : "",
    c.deletions > 0 ? plural(c.deletions, "deletion") : "",
    c.moves > 0 ? `${c.moves} moved` : "",
    c.formats > 0 ? plural(c.formats, "format change") : "",
  ].filter((k) => k !== "");
  const tracked = c.insertions + c.deletions + c.moves + c.formats;
  const parts = [
    tracked > 0
      ? `${plural(tracked, "tracked change")} (${kinds.join(", ")}${whose(c.authors, kinds.length)})`
      : "",
    c.comments > 0 ? plural(c.comments, "comment") : "",
    c.replies > 0 ? plural(c.replies, "reply", "replies") : "",
  ].filter((k) => k !== "");
  const last = parts.pop();
  const all = parts.length === 0 ? last : `${parts.join(", ")} and ${last}`;
  return last === undefined
    ? []
    : [`The saved file holds ${all}: a count of them in your reply takes these.`];
}

/**
 * After a tracked save that leaves words of its author's pending: how the next one changes them. A run took them for
 * marks to reject before the words could change, and wrote each again.
 */
const typedOver = (c: ReviewCount | null, r: { readonly mode: string; readonly author: string }): string[] =>
  r.mode === "tracked" && c?.typists.has(r.author) === true
    ? [
        "To change your pending words, type over them in their line; typing the old words back takes the change out.",
      ]
    : [];

/** A style's line the save gave another marker: the agent's look words go on it, the next save writes them. */
const MOVED =
  "Not written, and moved in your files to its style's line, under the marker the file now gives that style; the next save writes it:";
/** A save that wrote some lines says on its first line that the rest of it stands. */
const PART =
  " Some lines were not written (below): what is saved stays in the file, so fix only those lines and run ao save again.";

/** The receipt of one document's save. */
/**
 * `wasOf`: where an anchor's line was in the folder the save read, for the lines it took out. `held`: the saved
 * file's tracked changes and comments. `nowOf`: a ↳ line of before the save, as the folder now has it. `own`: what a
 * change did to the agent's own pending ones.
 */
export function aoReceipt(
  name: string,
  r: SaveReport,
  lineOf: LineOfAnchor,
  wasOf: LineOfAnchor = () => null,
  held: ReviewCount | null = null,
  nowOf: NowOf = () => null,
  own: OwnMarks = () => null,
): string {
  if (r.outcome === "refused") {
    const lines = refusedLines([...r.problems], lineOf);
    return [
      `Not saved: nothing was written to ${name}, and your files are as you left them.`,
      ...lines,
      lines.length === 0
        ? "The save named no line it could not write: run ao save again, and if it says this again, ao open --fresh and make the edit again."
        : `Fix those lines and run ao save again; to drop this save's edits instead, run ao open "${name}" --fresh (ao undo takes back the save before this one).`,
    ].join("\n");
  }
  const formless = r.untracked === true ? ", as Word has no tracked form for such a change" : "";
  const how = `${writtenAs(r.kinds, r.mode, r.author)}${formless}`;
  const apart = r.outcome === "partial" ? movedApart(r) : { left: [], moved: [] };
  const notWritten = refusedLines(apart.left, lineOf);
  // A ↳ line a save puts back is laid out as the document has it, not left as the agent wrote it.
  const putBack = refusedLines(restored(r.notes, lineOf, nowOf), lineOf);
  const inPart = r.outcome === "partial" || r.notes.some((n) => n.note === "link_left");
  const moved = apart.moved.flatMap((m) => [
    ...refusedLines(m.problems, lineOf),
    `  you wrote: ${m.wrote}`,
  ]);
  const captions = captionsKept(withMoves(r.lines, r.notes), r.notes);
  const lines = captions.lines;
  const said = [
    ...captions.said,
    ...facesKept(r.notes),
    ...rowsKept(r, lineOf),
    ...saidOnce(r, lineOf),
    ...unsaidLines(r.notes, r.mode === "tracked"),
    ...linesBack(r.notes),
    ...passagesMarked(r.notes),
    ...statesSaid(r.notes),
    ...lookalikesKept(r.notes),
    ...unshownLines(r.unshown ?? []),
  ];
  const looks = [...noteLines(r.looks ?? [], lineOf, wasOf), ...said];
  const untold =
    notWritten.length + putBack.length + moved.length === 0 &&
    !r.notes.some((n) => n.note === "table_counted");
  const changed =
    r.changes === 0
      ? [
          `${name}: ${untold ? noneNeeded(r.notes) : "nothing was written, since a save cannot write this save's edits (below)"}.`,
          ...looks,
        ]
      : [
          `Saved ${name}: ${plural(lines.length, "change")}, ${ownHow(own, lines, how)}.${inPart && notWritten.length + putBack.length + moved.length > 0 ? PART : ""}`,
          ...countLines(held),
          ...typedOver(held, r),
          ...looks,
          ...changeLines(lines, own),
        ];
  const undo =
    r.changes === 0 ? [] : [`ao undo "${name}" puts the file back as it was before this save.`];
  const proven =
    r.outcome === "applied" && r.unchanged !== null ? unchangedText(r.unchanged) : null;
  const unchanged = numbersMoved(r.notes)
    ? (proven?.replace(/^every other block/u, "every other block but for those numbers") ?? null)
    : proven;
  return [
    ...changed,
    ...pointingLines(r.notes, lineOf),
    ...(notWritten.length === 0
      ? []
      : [
          "Not written, and left in your files as you wrote them:",
          ...notWritten,
          ...(r.outcome === "partial" ? heldLines(r, lineOf, wasOf) : []),
        ]),
    ...(putBack.length === 0 ? [] : ["Not written, and put back in your files as the document has them:", ...putBack]),
    ...(moved.length === 0 ? [] : [MOVED, ...moved]),
    ...pageLines(r.outcome === "partial" ? r.pages : undefined),
    ...(unchanged === null ? [] : [`Proven unchanged: ${unchanged}.`]),
    ...undo,
  ].join("\n");
}

/**
 * The receipt with what the save wrote after its own lines taken out of what it proved unchanged: the page count in
 * the headers and footers (`count`), the entries of the tables of contents (`contents`).
 */
export const provenBut = (
  receipt: string,
  wrote: { readonly count: boolean; readonly contents: boolean },
): string =>
  receipt.replace(/^Proven unchanged: .*$/mu, (line) => {
    const but = wrote.contents
      ? line.replace(/every other block(?: but for those numbers)?/u, (all) =>
          all.endsWith("block") ? `${all} but for the table of contents` : `${all} and the table of contents`,
        )
      : line;
    return wrote.count ? but.replace("headers and footers", "$& but for the page count") : but;
  });
