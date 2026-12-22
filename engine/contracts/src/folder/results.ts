// doc_save's result as the agent reads it: the outcome on the first line and the last, each change by file, line and
// anchor, a refusal in a fixed order, and the claim. Under a tight budget the proven-unchanged line goes first, then
// what a change landed as and kept, then the marks new words took; a line that names an anchor or a folder line never
// goes, nor the outcome.
import type { ChangeCard } from "../change-card.ts";
import type { Mark } from "../projection.ts";
import { isWordNotChecked, renderCard } from "../results/check.ts";
import { drop, fit, keep, type Line } from "../results/text.ts";
import { writtenAs } from "../results/write.ts";
import { plural } from "../view/lines.ts";
import { builtEnd, claimLines, leftOf, listed } from "./claim-lines.ts";
import type { ChangeLine, KeptRows, Landed, Rewritten, SaveReport, Unchanged, Where } from "./report.ts";
import { heldParts, heldText, openParts, pagesLines } from "./held.ts";
import {
  labelComputedText,
  marginStyleText,
  OTHER_NOTES,
  passageLanguageText,
  styleLinesBackText,
  tableCountedText,
} from "./note-texts.ts";
import { restoredText } from "./restored.ts";
import type { ReceiptNote } from "../receipt-notes.ts";
import { firstUseText, noteText, numberingDirectText } from "../results/notes.ts";
import { styleChangedText } from "../results/style-changed.ts";
import type { FolderNote, FolderProblem, LineAt } from "./types.ts";

/** A refusal shows at most this many lines, the rest counted; a lower cap hides lines the agent then guesses at. */
export const SHOWN_PROBLEMS = 40;

const MARK_WORDS: Readonly<Record<Mark, string>> = {
  b: "bold",
  i: "italic",
  u: "underline",
  s: "strike",
  sup: "superscript",
  sub: "subscript",
};

const lineRef = (at: LineAt): string => `${at.file} line ${at.line}`;
const where = (w: Where): string =>
  w === null
    ? ""
    : "under" in w
      ? ` under "${w.under}"`
      : ` table row ${w.row}, column ${w.column}`;
const marksText = (marks: readonly Mark[]): string =>
  marks.length === 0 ? "no marks" : listed(marks.map((m) => MARK_WORDS[m]));

/** What a change deleted besides words, so the agent sees it took a picture and not only text. */
const objectsText = (objects: readonly string[]): string =>
  objects.length === 0
    ? ""
    : ` · ${objects.length === 1 ? "object" : "objects"} deleted: ${listed(objects)}`;

/** What a change landed as, as each typed write says it; nothing under a short report. */
function landedLines(landed: Landed | null, short: boolean, kept = ""): Line[] {
  if (short || landed === null) return [];
  const words = `${plural(landed.deleted, "word")} deleted, ${plural(landed.inserted, "word")} inserted`;
  return [drop(`  landed as: ${words}${kept}`, 2)];
}

/** A span's words before and now; words added beside none, as in an empty cell, as added. */
const parted = (was: string, now: string): string =>
  was === "" ? `added "${now}"` : `"${was}" → "${now}"`;

/** Why a header's or footer's line went that no line of the folder's deleted. */
export const UNSHOWN = ", as no section shows it now";

function changeLines(c: ChangeLine, short: boolean): Line[] {
  if (c.k === "text") {
    const spans = c.spans
      .map((x) =>
        x.whole === true
          ? `struck "${x.was}" and typed "${x.now}", whole: one deletion and one insertion`
          : parted(x.was, x.now),
      )
      .join(", ");
    const head = `${lineRef(c.at)} · {${c.anchor}}${short ? "" : where(c.where)}: ${spans}${c.made === undefined ? "" : ` ${c.made}`}${objectsText(c.objects)}`;
    const kept = c.kept.length === 0 ? "" : ` · kept: ${c.kept.join(", ")}`;
    return [keep(head), ...landedLines(c.landed, short, kept)];
  }
  if (c.k === "op" && c.noted === true) return [];
  if (c.k === "deleted") {
    const along = (c.struck ?? []).map((s) => `, and with it ${s}`).join("");
    const unshown = c.unshown === true ? UNSHOWN : "";
    const text = `"${c.text}"${objectsText(c.objects)}${along}${unshown}`;
    return [keep(`${c.at.file}, was line ${c.at.line} · {${c.anchor}} deleted: ${text}`)];
  }
  if (c.k === "inserted") {
    const anchors = c.anchors.map((a) => `{${a}}`).join(", ");
    const [words, whose] =
      c.own === undefined ? [c.look, "the look most of its lines have"] : [c.own, "its own look"];
    const took = words.length === 0 ? "" : `, with ${whose}: ${words.join(" · ")}`;
    const look =
      short || c.style === null
        ? ""
        : ` · ${c.style}${c.like === null ? "" : `, like {${c.like}}`}${took}`;
    return [
      keep(`${lineRef(c.at)} · new ${anchors}${short ? "" : ` ${c.place}`}: "${c.text}"${look}`),
      ...landedLines(c.landed, short),
    ];
  }
  return [
    keep(`${lineRef(c.at)} · ${c.anchor === null ? "" : `{${c.anchor}} `}${c.words}`),
    ...landedLines(c.landed, short),
  ];
}

/** Each ↳ line the save put back and each link it left, on its own line: it is printed in every applied save, since it names what to write. */
function restoredLines(notes: readonly FolderNote[]): Line[] {
  return notes.flatMap((n) =>
    n.note === "attach_restored"
      ? [keep(`note: ${lineRef(n.at)}: ${restoredText(n.was, n.wrote)}`)]
      : n.note === "part_left"
        ? [keep(`note: ${lineRef(n.at)}: ${n.said}`)]
        : [],
  );
}

/** What a note with a text of its own, or of its kind, says of its line. */
function phraseOf(
  n: Exclude<FolderNote, { note: "folded" | "marks_given" | "attach_restored" | "part_left" }>,
): string {
  if (n.note === "table_counted") return tableCountedText(n.words);
  if (n.note === "label_computed") return labelComputedText(n.typed, n.now);
  if (n.note === "style_line_back") return styleLinesBackText([n.style]);
  if (n.note === "state_look") return n.said;
  if (n.note === "margin_style") return marginStyleText(n.which);
  if (n.note === "passage_language") return passageLanguageText(n.language, n.document);
  return OTHER_NOTES[n.note];
}

function noteLine(notes: readonly FolderNote[]): Line[] {
  const folded = notes.flatMap((n) => (n.note === "folded" ? [n] : []));
  const count = folded.reduce((s, n) => s + n.count, 0);
  const lines = [...new Set(folded.map((n) => n.at.line))];
  const phrases =
    folded.length === 0
      ? []
      : [
          `${plural(count, "look-alike difference")} in unchanged words kept as the document has it (${plural(lines.length, "line", "lines").replace(/^\d+ /u, "")} ${listed(lines.map(String))})`,
        ];
  for (const n of notes)
    if (
      n.note !== "folded" &&
      n.note !== "marks_given" &&
      n.note !== "attach_restored" &&
      n.note !== "part_left"
    )
      phrases.push(`${lineRef(n.at)}: ${phraseOf(n)}`);
  return phrases.length === 0 ? [] : [keep(`notes: ${phrases.join("; ")}`)];
}

/** The core's note on the look of what a save wrote, a spacer line's in the folder's words. */
export function folderLookText(n: ReceiptNote): string {
  if (n.note === "spacers_removed")
    return `note: ${plural(n.count, "empty line")} that spaced the text went, and the space they gave with them; to keep it, give the style its space on its line in styles.md, as "8 pt after"`;
  if (n.note === "numbering_direct")
    return numberingDirectText(
      n.was === null
        ? `take "page numbers from ${n.now}" off the section's line`
        : `write "page numbers from ${n.was}" on the section's line again`,
    );
  if (n.note === "style_changed")
    return styleChangedText(n, "To make one follow, take that out of the [ ] or { } on its line");
  return n.note === "style_first_use"
    ? firstUseText(n, "to give it another look, write that look on its line in styles.md")
    : noteText(n);
}

const lookLines = (looks: readonly ReceiptNote[]): Line[] =>
  looks.map((n) => keep(folderLookText(n)));

/** The engine's keep of each table a save changed, said once: no change of the agent's, so no line of its own. */
const KEPT: { readonly [K in KeptRows["how"]]: string } = {
  kept: "keeps its last two rows together",
  freed: "no longer keeps its last two rows together: the row they were kept for is deleted",
  held: "keeps the rows it has now as it kept them before",
};
const keptLines = (kept: readonly KeptRows[] | undefined): Line[] =>
  (kept ?? []).map((k) => keep(`note: table {${k.table}} ${KEPT[k.how]}`));

/** What a save proved unchanged, in words; null when it proved nothing. */
export function unchangedText(u: Unchanged): string | null {
  const notes = (n: number, one: string): string | null =>
    n === 0 ? null : n === 1 ? `the ${one}` : `the ${n} ${one}s`;
  const comments =
    u.comments.kept === 0
      ? null
      : u.comments.kept === u.comments.of
        ? notes(u.comments.kept, "comment")
        : `${plural(u.comments.kept, "other comment")}`;
  const items = [
    u.everyOtherBlock ? "every other block" : null,
    u.headersFooters ? "headers and footers" : null,
    notes(u.footnotes, "footnote"),
    notes(u.endnotes, "endnote"),
    comments,
    u.parts === 0 ? null : `${u.parts} other ${u.parts === 1 ? "part" : "parts"} of the file`,
  ].filter((x): x is string => x !== null);
  if (items.length === 0) return null;
  return items.length === 1
    ? (items[0] ?? null)
    : `${items.slice(0, -1).join(", ")}, and ${items.at(-1) ?? ""}`;
}

function unchangedLine(u: Unchanged | null): Line[] {
  const text = u === null ? null : unchangedText(u);
  return text === null ? [] : [drop(`proven unchanged: ${text}`, 1)];
}

/**
 * The turn's card, printed whole by each save that closes the turn, as the typed finish prints it: what changed,
 * was reviewed and commented, untracked, and not checked, for the whole turn.
 */
function cardLines(card: ChangeCard | null, built = false): Line[] {
  if (card === null) return [];
  return renderCard(card)
    .split("\n")
    .flatMap((l) => (built && isWordNotChecked(l) ? [] : [drop(l, 1)]));
}

type AppliedReport = Extract<SaveReport, { outcome: "applied" }>;
type PartialReport = Extract<SaveReport, { outcome: "partial" }>;

function rewrittenLines(rewritten: readonly Rewritten[]): Line[] {
  return rewritten.map((f) => {
    const parts = f.lines.map((l) =>
      "reads" in l
        ? `line ${l.line} now holds ${l.reads}`
        : `line ${l.line} now starts with {${l.starts}}`,
    );
    return keep(`${f.file} rewritten: ${parts.join("; ")}`);
  });
}

/**
 * The first line. A save that carries only a claim says no line changed, at which draft and as whom. One whose claim
 * is not accepted with an attempt left says its changes are not yet saved; at the last attempt the turn saves them.
 */
function firstLine(r: AppliedReport): string {
  const how = writtenAs(r.kinds, r.mode, r.author);
  if (r.replayed)
    return `APPLIED doc_save · replayed: this save was already applied, and nothing new was written · draft ${r.draft.after} · ${how}`;
  const only = r.changes === 0;
  const did = only ? "claim only: no line changed in this save" : plural(r.changes, "change");
  const draft = only ? `draft ${r.draft.after}` : `draft ${r.draft.before} → ${r.draft.after}`;
  if (r.claim.k === "accepted") return `APPLIED doc_save · ${did} · ${draft} · ${how}`;
  // A close that left the file as it was says so first, never "APPLIED" beside "nothing was saved".
  if (r.claim.k === "closed" && r.claim.version === null)
    return `NOTHING SAVED doc_save · ${did} · ${r.claim.failedChecks ? "the turn's changes failed ao's checks of the file, so it keeps its last version" : "nothing reached the file"} · closed`;
  const left =
    r.built === undefined ? `claim not accepted · ${leftOf(r.claim)}` : (r.built.open ?? "closed");
  return only || r.claim.k === "closed"
    ? `APPLIED doc_save · ${did} · ${draft} · ${how} · ${left}`
    : `APPLIED doc_save · ${did} in the draft, not yet saved · ${left}`;
}

/** One note per `now` the save read as a deletion's "", with the anchors it was sent for, as input_repaired is. */
function repairLines(repaired: AppliedReport["repaired"]): Line[] {
  const byNow = new Map<string, string[]>();
  for (const r of repaired) byNow.set(r.now, [...(byNow.get(r.now) ?? []), `{${r.anchor}}`]);
  return [...byNow].map(([now, anchors]) =>
    keep(`note: now "${now}" for ${listed(anchors)} was read as "", the claim of a deleted line`),
  );
}

function endLine(r: AppliedReport): string {
  if (r.built !== undefined) return builtEnd(r.claim);
  if (r.claim.k === "accepted")
    return "END applied · the document is saved · now tell the user what changed in it";
  if (r.claim.k === "mismatch")
    return `END not accepted · ${leftOf(r.claim)} · draft ${r.draft.after}`;
  return r.claim.version === null
    ? "END closed · nothing was saved · tell the user what was not saved and why"
    : "END closed · the document is saved · tell the user what changed in it and what was not done";
}

function appliedText(r: AppliedReport, budget: number): string {
  // A claim that closed the turn, accepted or at its last attempt, gets the whole report.
  const final = r.claim.k !== "mismatch";
  const marks = (n: Extract<FolderNote, { note: "marks_given" }>): Line =>
    drop(`  marks: "${n.words}" took ${marksText(n.marks)} from the word it replaced`, 3);
  const body = r.lines.flatMap((c) => [
    ...changeLines(c, !final),
    ...(final && c.k === "text"
      ? r.marks.filter((m) => m.at.line === c.at.line && m.at.file === c.at.file).map(marks)
      : []),
  ]);
  const rewritten = rewrittenLines(r.rewritten);
  const card = cardLines(r.card, r.built !== undefined);
  return fit(
    [
      keep(firstLine(r)),
      ...body,
      ...(final ? noteLine(r.notes) : []),
      ...lookLines(r.looks ?? []),
      ...keptLines(r.kept),
      ...restoredLines(r.notes),
      ...repairLines(r.repaired),
      ...(r.built === undefined ? claimLines(r.claim, r.lines) : r.built.body.map(keep)),
      ...(final ? [...rewritten, ...unchangedLine(r.unchanged), ...card] : []),
      keep(endLine(r)),
    ],
    budget,
  );
}

/** A refusal's lines in a fixed order: each refused line with what it says and the line to write, then a count. */
function problemLines(problems: readonly FolderProblem[]): {
  readonly lines: Line[];
  readonly n: number;
  readonly groups: number;
} {
  const byLine = new Map<string, FolderProblem[]>();
  for (const p of problems) {
    const key = p.at === null ? "" : `${p.at.file}\u0000${p.at.line}`;
    byLine.set(key, [...(byLine.get(key) ?? []), p]);
  }
  const groups = [...byLine.values()];
  const shown = groups.slice(0, SHOWN_PROBLEMS);
  const n = groups.filter((g) => g[0]?.at !== null).length;
  const body = shown.flatMap((g) => {
    const p = g[0] as FolderProblem;
    const said = [...new Set(g.map((x) => x.said))].join(" ");
    const head = p.at === null ? said : `${lineRef(p.at)}: ${said}`;
    const instead = g.find((x) => x.instead !== null)?.instead ?? null;
    return [keep(head), ...(instead === null ? [] : [keep(`  write instead: ${instead}`)])];
  });
  const more = groups.length - shown.length;
  const lines = [
    keep(n === 0 ? "the save cannot run:" : `${plural(n, "line")} cannot be saved:`),
    ...body,
    ...(more > 0 ? [keep(`and ${plural(more, "more line")} like these`)] : []),
  ];
  return { lines, n, groups: groups.length };
}

function refusedText(r: Extract<SaveReport, { outcome: "refused" }>, budget: number): string {
  const { lines, n, groups } = problemLines(r.problems);
  const marks = r.marks.map((m) =>
    keep(
      `  line ${m.at.line}: "${m.words}" would take ${marksText(m.marks)} from the word it replaces`,
    ),
  );
  return fit(
    [
      keep(
        "REFUSED doc_save · nothing was saved · your files are as you left them · no claim attempt used",
      ),
      ...lines,
      ...(r.held.length === 0 ? [] : [keep(heldText(r.held)), ...marks]),
      keep(
        n === 0
          ? "END refused · fix what it says and call doc_save again"
          : `END refused · fix the ${groups === 1 ? "line" : "lines"} and call doc_save again`,
      ),
    ],
    budget,
  );
}

/**
 * A save that applied its valid changes and left the refused lines in the folder as written. It judged no claim,
 * so the agent fixes the lines or writes them as the document has them, and claims the whole turn in its next save.
 */
function partialText(r: PartialReport, budget: number): string {
  const how = writtenAs(r.kinds, r.mode, r.author);
  const { lines, groups } = problemLines(r.problems);
  const not = plural(groups, "line");
  const held =
    r.held.length === 0
      ? []
      : [keep(`held back with them: ${plural(r.held.length, "change")}: ${heldParts(r.held)}`)];
  const open = r.problems.length === 0 && r.pages !== undefined ? r.pages : null;
  const parts =
    open !== null
      ? openParts(open)
      : {
          head: `SAVED IN PART doc_save · ${not} not saved`,
          mid: [
            ...pagesLines(r.pages),
            keep("claim: not judged while a line is refused · no claim attempt used"),
          ],
          end: `END saved in part · the ${groups === 1 ? "refused line is" : "refused lines are"} in your files as you wrote ${groups === 1 ? "it" : "them"}: fix each, or write it as written instead and name it in notDone, then call doc_save again with your claim`,
        };
  const [name, ...rest] = parts.head.split(" · ");
  const saved = `${plural(r.changes, "change")} saved`;
  const draft = `draft ${r.draft.before} → ${r.draft.after}`;
  return fit(
    [
      keep([name, saved, ...rest, draft, how].join(" · ")),
      ...r.lines.flatMap((c) => changeLines(c, false)),
      ...noteLine(r.notes),
      ...lookLines(r.looks ?? []),
      ...keptLines(r.kept),
      ...restoredLines(r.notes),
      ...(open === null ? lines : []),
      ...held,
      ...rewrittenLines(r.rewritten),
      ...parts.mid,
      keep(parts.end),
    ],
    budget,
  );
}

export function renderSaveReport(r: SaveReport, budgetChars: number): string {
  if (r.outcome === "applied") return appliedText(r, budgetChars);
  return r.outcome === "partial" ? partialText(r, budgetChars) : refusedText(r, budgetChars);
}
