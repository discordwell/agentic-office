// The receipt of ao bring: what each copy's authors brought, a line for each thing not brought as it stood and why,
// then what the file holds and what the bring checked. The data is the core's (core/bring/report.ts).
import { KIND_WORDS } from "@agentic-office/contracts/view";
import type { BringReport, ChangeSaid, Failed, Left, LeftChange, Taken } from "../core/index.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;
const q = (s: string): string => `"${s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`}"`;

/** What a change does, in a reader's words. */
function did(c: ChangeSaid): string {
  if (c.deleted !== "" && c.inserted !== "")
    return `replaced ${q(c.deleted)} with ${q(c.inserted)}`;
  return c.deleted !== "" ? `deleted ${q(c.deleted)}` : `typed ${q(c.inserted)}`;
}

function line(l: Left, copy: (k: number) => string): string {
  switch (l.k) {
    case "untracked":
      return `${copy(l.copy)} changed ${q(l.file)} without tracking, to ${q(l.theirs)}: left as the file has it, with none of that copy's changes to it.`;
    case "only_file":
      return `${copy(l.copy)} lacks ${q(l.text)}, and no tracked change deletes it: left as the file has it.`;
    case "only_copy":
      return `${copy(l.copy)} holds ${q(l.text)}, which the file lacks, and no tracked change inserts it: not brought.`;
    case "same":
      return `In ${q(l.where)}, ${l.change.author} (${copy(l.change.copy)}) made the same change as ${l.other?.author ?? "another"}: brought once, under ${l.other?.author ?? "the first"}.`;
    case "beside":
      if (l.change.deleted !== "" && l.other?.inserted === "")
        return `In ${q(l.where)}, ${l.other.author} deleted ${q(l.change.deleted)} and ${l.change.author} replaced it with ${q(l.change.inserted)}: the deletion is pending under ${l.other.author}, the insertion beside it. To take ${l.other.author}'s, reject ${l.change.author}'s insertion; the two together are ${l.change.author}'s replacement. ${NEITHER}`;
      return l.change.deleted !== "" && l.other !== null
        ? `In ${q(l.where)}, ${l.other.author} and ${l.change.author} both replaced ${q(l.change.deleted)}, with ${q(l.other.inserted)} and ${q(l.change.inserted)}: both insertions are pending side by side, the deletion under ${l.other.author}. To take one, reject the other's insertion. ${NEITHER}`
        : `In ${q(l.where)}, ${l.other?.author ?? "another"} typed ${q(l.other?.inserted ?? "")} and ${l.change.author} typed ${q(l.change.inserted)} at one place: both are pending side by side. To take one, reject the other. ${NEITHER}`;
    case "clash":
      return `Clash in ${q(l.where)}: ${l.other?.author ?? "another"} ${l.other === null ? "changed it" : did(l.other)}, and ${l.change.author} (${copy(l.change.copy)}) ${did(l.change)}. ${l.other?.author ?? "The first"}'s is pending; ${l.noted ? noted(l.change, l.other?.author ?? null) : `${l.change.author}'s is left out: raise it in a comment if it matters.`}`;
    case "pending":
      return `In ${q(l.where)}, ${l.change.author} (${copy(l.change.copy)}) ${did(l.change)} where the file's own pending change is: ${l.noted ? noted(l.change, null) : "left out, so neither is written over the other."}`;
    case "inside":
      return `In ${q(l.where)}, ${l.change.author} (${copy(l.change.copy)}) ${did(l.change)} ${l.other === null ? "around or inside the file's own pending change" : `where ${l.other.author} ${did(l.other)}`}: both are pending, the words typed inside the deletion. To take one, reject the other's ↳ lines. ${NEITHER}`;
    case "lacks": {
      const what = [
        ...(l.changes === 0 ? [] : [`${l.changes} of the file's pending changes`]),
        ...(l.comments === 0 ? [] : [`${l.comments} of its comments`]),
      ];
      return `${copy(l.copy)} does not hold ${what.join(" or ")} as the file does: they stay as the file has them.`;
    }
    case "unsupported":
      return `In ${q(l.where)}, ${l.change.author}'s change (${did(l.change)}) holds a picture, link, note or field that ao does not carry from one file to another: not brought.`;
    case "format":
      return `In ${q(l.where)}, ${l.author} (${copy(l.copy)}) changed the formatting, tracked, which ao bring does not carry: not brought.`;
    case "part":
      return `${copy(l.copy)} holds ${plural(l.count, "tracked change")} in ${l.part}, which ao bring does not read: not brought.`;
    case "comment":
      return l.why === "same"
        ? `${l.author}'s comment ${q(l.text)} is in ${copy(l.copy)} and an earlier copy: brought once.`
        : `${who(l.author)}'s ${l.why === "thread" ? "reply" : "comment"} "${flat(l.text)}" (${copy(l.copy)}) ${placeless(l.why, l.where)}: not brought. Raise it in a comment if it matters.`;
    case "stood":
      return `${who(l.author)}'s comment ${q(l.text)} (${copy(l.copy)}) stood on ${q(l.on)}, which the file does not have there: brought on ${l.now === "" ? "that place" : q(l.now)} in ${q(l.where)}.`;
    case "pictureless":
      return `${who(l.author)}'s comment ${q(l.text)} (${copy(l.copy)}) is brought without the picture or object it holds, which ao does not carry from one file to another.`;
    case "row":
      return l.why === "same"
        ? `${l.author} (${copy(l.copy)}) made the same row change to ${q(l.text)} as an earlier copy: brought once.`
        : `${l.author}'s new row ${q(l.text)} (${copy(l.copy)}) holds a picture, link or field that ao does not carry from one file to another: not brought.`;
    case "new_table":
      return `${copy(l.copy)} inserts a whole table, tracked, which ao bring does not carry: not brought.`;
    case "hidden":
      return `${l.author}'s comment ${q(l.text)} (${copy(l.copy)}) is brought on words another copy deletes, so Word does not show it until that deletion is decided.`;
    case "widened":
      return `${l.author}'s comment ${q(l.text)} (${copy(l.copy)}) sits on words another copy deletes, so its range now takes in ${q(l.kept)} beside them, as Word shows no comment on deleted words alone.`;
    case "other_document":
      return `${copy(l.copy)} is not a copy of this document: too few of its paragraphs line up with the file's. Nothing of it is brought.`;
    case "unasked":
      return `No change, comment, paragraph or row of the copies holds ${q(l.words)}: nothing is brought for it.`;
    case "failed":
      return `${failed(l.what, copy)}: not brought, as the bring's own check found that ${l.why}. Everything else is brought; if it should stand, make it yourself with --author.`;
    case "linked":
      return `In ${q(l.where)}, ${who(l.change.author)}'s change (${did(l.change)}) goes with a change of ${copy(l.change.copy)} that is not brought: not brought either.`;
  }
}

const who = (author: string): string => (author === "" ? "an author with no name" : author);

/** A comment's words whole, on one line: the receipt is the one place that still holds a comment not brought. */
const flat = (s: string): string => s.replace(/\s+/gu, " ").trim();

/** Where a comment that is not brought stands in its copy. */
function placeless(why: Exclude<Extract<Left, { k: "comment" }>["why"], "same">, part: string): string {
  switch (why) {
    case "thread":
      return "answers a comment that is not brought";
    case "unmarked":
      return "is in that copy's list of comments but on no words of its text";
    case "header":
      return `stands in ${part.slice(part.lastIndexOf("/") + 1)}, a header or footer, where Word keeps no comments`;
    case "box":
      return "stands in a text box or a row that is not brought";
    case "paragraph":
      return "stands in a paragraph that only that copy has";
    case "note":
      return "stands in a footnote or endnote that only that copy has";
  }
}

/** The one edit that leaves neither of two pending changes pending, each set aside for the reader (core/bring/leave.ts). */
const NEITHER =
  'To leave neither pending, turn their ↳ lines\' "pending" into "comment" and save: each is then set aside in a comment that says it.';

/**
 * Where a left-out change stands: in a comment that names its author and says it, the one word that makes it a change,
 * the deleted line that leaves the pending side (`other`'s) alone, and the one word that makes the pending side such a
 * comment too, so that neither is pending.
 */
const noted = (c: ChangeSaid, other: string | null): string => {
  const theirs = other === null ? "the pending change's" : `${who(other)}'s`;
  return `${who(c.author)}'s is set aside in a comment on those words that names them and says the change, as a word holds one deletion: to make it their change instead, turn that ↳ comment line's "comment" into "pending" (or "accept") and save. To take ${other === null ? "the pending change" : `${who(other)}'s`} alone, delete that ↳ comment line. To leave neither pending, turn ${theirs} ↳ line's "pending" into "comment" and save.`;
};

/** What the reviewer did, in a reader's words: who, where, and the words before and after. */
function failed(f: Failed, copy: (k: number) => string): string {
  switch (f.k) {
    case "change":
      return `In ${q(f.where)}, ${who(f.change.author)} (${copy(f.change.copy)}) ${did(f.change)}, so that ${q(f.before)} reads ${q(f.after)}`;
    case "move":
      return `${who(f.author)} (${copy(f.copy)}) moved the paragraph ${q(f.text)} ${f.to === "" ? "to the end" : `to before ${q(f.to)}`}${f.after === f.text ? "" : `, where it reads ${q(f.after)}`}`;
    case "row":
      return `${who(f.author)} (${copy(f.copy)}) ${f.deleted ? "deleted" : "inserted"} the row ${q(f.text)}`;
    case "comment":
      return `${who(f.author)}'s comment ${q(f.text)} (${copy(f.copy)})`;
  }
}

/** What became of the bring: written, nothing to bring, or refused by its own check. */
export type Brought = "written" | "nothing" | "refused";

const HEAD: Readonly<Record<Brought, string>> = {
  written: "Brought into",
  nothing: "Nothing to bring into",
  refused: "Not brought into",
};

/** The receipt. */
export function bringReceipt(name: string, r: BringReport, done: Brought): string {
  const written = done === "written";
  const copy = (k: number): string => r.copies[k] ?? `copy ${k + 1}`;
  const per = r.copies.map((c, k) => {
    const mine = r.counts.filter((x) => x.copy === k && (x.changes > 0 || x.comments > 0));
    const said = mine.map(
      (x) => `${x.author} ${plural(x.changes, "change")}, ${plural(x.comments, "comment")}`,
    );
    return `- ${c}: ${said.length === 0 ? "nothing new" : said.join("; ")}`;
  });
  const left = r.left.map((l) => `- ${line(l, copy)}`);
  const total = r.pending.reduce((n, p) => n + p.n, 0);
  const by = r.pending.map((p) => `${p.author || "no author"} ${p.n}`).join(", ");
  return [
    `${HEAD[done]} ${name} from ${r.copies.length} ${r.copies.length === 1 ? "copy" : "copies"}:`,
    ...per,
    ...(left.length === 0 ? [] : ["Not brought as it stood:", ...left]),
    `${name} now holds ${plural(total, "pending change")}${total === 0 ? "" : ` (${by})`} and ${plural(r.comments, "comment")}.`,
    ...(written
      ? [
          "Checked before writing: rejecting every brought change gives the file as it was, and each copy's changes alone give that copy's text, but where a line above says otherwise.",
        ]
      : []),
  ].join("\n");
}

/** How a person made a set-aside comment on the taken words hers, so the take kept it. */
const KEPT_WHY: Readonly<Record<Taken["kept"][number]["why"], string>> = {
  edited: "a person edited it after it was set aside",
  resolved: "a person resolved it",
};

/** One comment made into the change it says: where, whose, its words before and after, what it rejected and kept. */
function takenLine(t: Taken): string {
  const how =
    t.ask.mode === "pending"
      ? `pending under ${who(t.author)}, ${t.date.slice(0, 10) || "no date"}`
      : "written directly";
  const beside = t.beside === undefined ? "" : ` ${t.beside.before ? "before" : "after"} ${q(t.beside.words)}`;
  const now =
    t.inserted === ""
      ? `${q(t.deleted)} is deleted`
      : t.deleted === ""
        ? `${q(t.inserted)} is inserted${beside}`
        : `${q(t.deleted)} reads ${q(t.inserted)}`;
  const gone = t.rejected.map(
    (r) => `${who(r.author)}'s pending ${KIND_WORDS[r.kind]} ${q(r.text)}`,
  );
  const dropped = t.dropped.map((d) => `the comment that reads ${d}`);
  const kept = t.kept.map((k) => ` Kept, as ${KEPT_WHY[k.why]}: the comment that reads ${k.text}.`);
  return `- In ${q(t.where)}, the comment that says ${who(t.author)}'s change is now that change: ${now}, ${how}.${gone.length === 0 ? "" : ` Rejected, as it changes the same words: ${gone.join("; ")}.`}${dropped.length === 0 ? "" : ` Deleted, as it says a change of the same words: ${dropped.join("; ")}.`}${kept.join("")}`;
}

/** One pending change set aside in a comment: where, whose, the comment's words, and the edit that takes it back. */
const leftLine = (l: LeftChange): string =>
  `- In ${q(l.where)}, ${who(l.reviewer)}'s pending ${l.kind} is now a comment under ${who(l.author)}: ${l.said}. Turning its ↳ comment line's "comment" into "pending" makes it ${who(l.reviewer)}'s change again, dated ${l.date.slice(0, 10) || "no date"}.`;

/**
 * The receipt of a save that made pending changes their authors' comments, or comments the changes they say
 * (cli/src/take.ts).
 */
export function takeReceipt(
  name: string,
  taken: readonly Taken[],
  left: readonly LeftChange[] = [],
): string {
  const done = [
    ...(left.length === 0
      ? []
      : [
          `${plural(left.length, "pending change")} set aside${left.length === 1 ? "" : ", each"} in a comment that says it`,
        ]),
    ...(taken.length === 0
      ? []
      : [
          taken.length === 1
            ? "1 comment made into the change it says, the comment gone"
            : `${taken.length} comments, each made into the change it says, the comments gone`,
        ]),
  ];
  return [
    `Saved ${name}: ${done.join("; ")}:`,
    ...left.map(leftLine),
    ...taken.map(takenLine),
    ...(left.length === 0
      ? []
      : [
          "Checked before writing: the file reads as with each such change rejected, its comment on the words it changed.",
        ]),
    ...(taken.length === 0
      ? []
      : [
          "Checked before writing: rejecting it gives the file with those changes rejected, and accepting it gives the words the comment said.",
        ]),
  ].join("\n");
}
