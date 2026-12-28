// A deck save's receipt in the folder's words: each line written, each line not written with the engine's whole
// reason, the ⚑ lines new on the slides the save changed, and what the engine proved unchanged.
import type { DeckApplied } from "@agentic-office/contracts";
import { PUT_BACK } from "@agentic-office/service/ao/deck";
import type { SlideSaid } from "./bands.ts";
import { countedBy, toldOnce } from "./by-slide.ts";
import { isDeletion, q, type At, type Noted, type Problem } from "./change.ts";
import { movedAlike, type Told } from "./moved-alike.ts";
import { newLines, untakenOnce } from "./untaken.ts";
import { refusedAlike, type Refused } from "./refused-alike.ts";
import type { Sent } from "./send.ts";
import type { Idle } from "./unprinted.ts";

/** A save of more written lines than this lists the first FIRST and each that tells what ao did beside; it counts the rest. */
const LISTED = 30;
const FIRST = 12;

const where = (at: At): string => (at.line === null ? at.file : `${at.file} line ${at.line}`);

/** The ⚑ lines of a slide file, with the piece line each sits under. */
export function flagsOf(text: string): Map<string, string> {
  const out = new Map<string, string>();
  let piece = "";
  text.split("\n").forEach((l, i) => {
    const s = l.trim();
    if (/^\{[a-z0-9]+\} /u.test(s) && / · x [\d.-]+ y /u.test(s)) piece = s.split(" · ")[0] ?? "";
    // A slide's own ⚑ line sits under its head, above every piece.
    if (s.startsWith("⚑"))
      out.set(`${piece} ${s}`, piece === "" ? `line ${i + 1}: ${s}` : `line ${i + 1} ${piece}: ${s}`);
  });
  return out;
}

/** A flag of a slide's empty part: the inches it names say where the content ends, which is no distance past anything. */
const EMPTY_PART = /^⚑ content ends /u;

/**
 * A ⚑ line, keyed as flagsOf keys it, as one fault: its words, and its piece's after the anchor, with each figure outside
 * a quotation as #, so that a chart with fewer categories has the fault it had; without what deleting the line does, and the inches it names first as how far the fault goes, null for a flag of no distance.
 */
export function flagFault(key: string): { readonly kind: string; readonly by: number | null } {
  const at = Math.max(0, key.indexOf("⚑"));
  // The free place a flag on a master's picture offers is no part of the fault (master-met.ts).
  const flag = key.slice(at).replace(` ${PUT_BACK}`, "").replace(/( run into it| the slide's \w+ edge): .*$/u, "$1");
  const by = EMPTY_PART.test(flag) ? undefined : /(\d+\.\d\d) in\b/u.exec(flag)?.[1];
  const plain = (text: string): string => text.split(/("[^"]*"|^\{[a-z0-9]+\})/u).map((s, i) => (i % 2 === 1 ? s : s.replace(/\d[\d,.]*/gu, "#"))).join("");
  return { kind: `${plain(key.slice(0, at))}${plain(flag)}`, by: by === undefined ? null : Number(by) };
}

/** Whether a fault that went `was` inches goes no farther `now`; so does one of no distance. */
export const noFarther = (was: number | null, now: number | null): boolean =>
  was === null || now === null || now - was < 0.01;

/**
 * The flags of a slide's file that its file before the save did not hold: one whose figures alone changed is the one
 * it was, unless it now goes farther, where that one is gone; beside it, it is another.
 */
function flagsAdded(before: ReadonlySet<string>, now: ReadonlyMap<string, string>): (readonly [string, string])[] {
  const gone = [...before].filter((k) => !now.has(k)).map(flagFault);
  return [...now].filter(([key]) => {
    if (before.has(key)) return false;
    const f = flagFault(key);
    const was = gone.findIndex((g) => g.kind === f.kind && noFarther(g.by, f.by));
    if (was >= 0) gone.splice(was, 1);
    return was < 0;
  });
}

/**
 * The ⚑ lines on the touched slides' new files that their files before the save did not hold (flagsAdded), nor the deck
 * at ao open (`atOpen`, faults.ts); an overlap is named with the others on its slide (overlaps.ts).
 */
export function newFlags(
  before: ReadonlyMap<string, string>,
  after: ReadonlyMap<string, { readonly file: string; readonly text: string }>,
  atOpen: (slide: string, key: string, now: string) => boolean,
): SlideSaid[] {
  const out: SlideSaid[] = [];
  for (const [slide, now] of after) {
    const had = new Set(flagsOf(before.get(slide) ?? "").keys());
    for (const [key, line] of flagsAdded(had, flagsOf(now.text)))
      if (!line.includes(": ⚑ in front of ") && !atOpen(slide, key, now.text))
        out.push({ anchor: slide, line: `- ${now.file} ${line}` });
  }
  return out;
}

/** What the applied writes proved: the slides and the deck's shared parts no write changed. */
function proven(applied: readonly DeckApplied[], slides: number, touched: number): string | null {
  const facts = applied.flatMap((a) => a.surfaces);
  if (facts.length === 0) return null;
  const named = facts.filter((f) => "named" in f.surface);
  const sharedChanged = named.some((f) => f.state !== "proven_unchanged");
  const others = Math.max(0, slides - touched);
  const parts = [
    ...(others > 0 ? [`the other ${others} slide${others === 1 ? "" : "s"}`] : []),
    ...(sharedChanged ? [] : ["the layouts, the masters and the theme"]),
  ];
  return parts.length === 0 ? null : `Proven unchanged: ${parts.join(", ")}.`;
}

export interface ReceiptOf {
  readonly name: string;
  /** Its written lines are those the file read back holds; its refused ones every line it does not. */
  readonly sent: Sent;
  readonly problems: readonly Problem[];
  /** Lines that leave out their colours and ask no others (diff-colours.ts), each with the colours. */
  readonly stays: readonly Problem[];
  /** The slides that stand empty for a third of their height or more (bands.ts), a line each. */
  readonly empty: readonly string[];
  readonly flags: readonly SlideSaid[];
  readonly slides: number;
  readonly touched: number;
  /** The checks of the file that the deck this save made failed, so nothing was written; empty when it was. */
  readonly failed: readonly string[];
  /** What the save's checks could not confirm, a fault the file held before this save among them. */
  readonly unconfirmed: readonly string[];
  /** Written lines the file spells with no-break spaces where the line has spaces, or the other way. */
  readonly respelled: readonly { readonly at: At; readonly now: string }[];
  /** The copied slides' files whose other lines a save's later pass writes, if any; null in its first. */
  readonly copies: ReadonlySet<string> | null;
  /** The folder's saves whose writes the file still holds, as its undo record keeps them. */
  readonly earlier: number;
  /** Bold or italic a line types on words that have it already. */
  readonly already: readonly (Idle & { readonly at: At })[];
  readonly noted: readonly Noted[];
}

/** A mark's word, and the sign a line marks it with. */
const SHOWN = { b: ["bold", "**"], i: ["italic", "*"] } as const;

/** What a save that wrote nothing leaves in the file from the folder's earlier saves, which "Not saved" alone hides. */
const keeps = (earlier: number): string =>
  earlier === 0
    ? ""
    : ` by this save; it keeps what the folder's earlier save${earlier === 1 ? "" : "s"} wrote`;

function headOf(x: ReceiptOf, notWritten: number): string[] {
  const n = x.sent.written.filter((c) => c.quiet !== true).length;
  if (x.failed.length > 0)
    return [
      x.copies !== null
        ? "None of them was written: the deck they made fails a check of the file:"
        : `Not saved: ${x.name} is as it was. The deck this save made fails a check of the file, so the save wrote nothing:`,
      ...x.failed.map((f) => `- ${f}`),
      "Change what the check names, or the line that caused it, and save again.",
    ];
  if (n === 0 && notWritten === 0)
    return [`Nothing to write: ${x.name} already holds what each changed line asks.`];
  if (n === 0)
    return [
      x.copies !== null
        ? `None of them was written to ${x.name}.`
        : `Not saved: no line of the folder was written to ${x.name}${keeps(x.earlier)}.`,
    ];
  return [
    `Saved ${x.name}: ${n} change${n === 1 ? "" : "s"} written${notWritten === 0 ? "" : `, ${notWritten} not`}.`,
  ];
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/**
 * What each copied slide with a line not written holds, said in one place: its slide's pieces, the lines of it that
 * are written, and each piece that a line not written was to replace.
 */
function copiesHold(x: ReceiptOf): string[] {
  if (x.failed.length > 0) return [];
  return [...(x.copies ?? [])].flatMap((file) => {
    const problems = x.problems.filter((p) => p.at.file === file);
    const refused = x.sent.refused.map((r) => r.change).filter((c) => c.at.file === file);
    if (problems.length + refused.length === 0) return [];
    const stays = [
      ...problems.flatMap((p) => p.stays ?? []),
      ...refused.filter(isDeletion).map((c) => c.what.replace(/ deleted\b.*$/u, "")),
    ];
    const n = x.sent.written.filter((c) => c.at.file === file && c.quiet !== true).length;
    const next = n === 0 ? "" : n === 1 ? " and the change listed next" : ` and the ${n} changes listed next`;
    const still = stays.length === 0 ? "" : ` It still holds ${listed(stays)}, which a line not written was to replace.`;
    return [`${file}, the copy, holds its slide's pieces as copied above${next}.${still}`];
  });
}

/** What a slide with much of it empty is to a person who sees it; its ⚑ on the same space is named in this list alone. */
const EMPTY =
  "Slides this save added or rearranged that stand empty for a third or more of their space, which looks unfinished: fill each, or say in the reply why it stays:";

/** The head over the parts of lines a save does not write, by what they are. */
const LEFT = {
  link: "Links not written (their lines' words are, as the folder now shows them):",
  arrow: "Not written (the folder now shows each as the file has it):",
} as const;

/** The lines written: all of a few; of many the first, each that tells what ao did beside it, and the rest by slide. */
function writtenLines(sent: Sent): string[] {
  const written = movedAlike(sent.written.filter((c) => c.quiet !== true));
  const then = (c: Told): string => ("then" in c && c.then !== undefined ? `\n  ${c.then}` : "");
  const file = (c: Told): string => ("file" in c ? c.file : c.at.file);
  const plain = written.filter((c) => then(c) === "");
  const more = new Set(written.length > LISTED ? plain.slice(FIRST) : []);
  return [
    ...written
      .filter((c) => !more.has(c))
      .map((c) => `- ${"file" in c ? c.file : where(c.at)}: ${c.what}${then(c)}`),
    ...(more.size === 0
      ? []
      : [`- and ${more.size} more, each as the folder now shows it: ${countedBy([...more].map(file))}`]),
  ];
}

export function deckReceipt(x: ReceiptOf): string {
  const { sent } = x;
  // A copy that is not made is named once, with all its words: its paragraphs' steps say nothing more.
  const unmade = new Set(sent.refused.map((r) => r.change.makes));
  const back = x.problems.filter((p) => p.back === true).map((p) => `- ${where(p.at)}: not written: ${p.why}`);
  const problems = untakenOnce(x.problems.filter((p) => p.back !== true));
  const no: Refused[] = [
    ...sent.refused
      .filter((r) => r.change.copied === undefined || !unmade.has(r.change.after ?? undefined))
      .map((r) => ({
        at: r.change.at,
        what: r.change.what,
        so: r.change.copied === undefined ? "" : `, so ${r.change.copied.holds}`,
        why: r.why,
      })),
    ...problems.map((p) => ({ at: p.at, what: null, so: "", why: p.why })),
  ];
  const refused = refusedAlike(no, where);
  const count = new Set(no.map((r) => JSON.stringify([where(r.at), r.what, r.why]))).size;
  const [left, noted] = [x.noted.filter((n) => n.left !== undefined), x.noted.filter((n) => n.left === undefined)];
  const head = headOf(x, count + back.length + left.length);
  const shown = writtenLines(sent);
  const proof =
    x.failed.length > 0 || sent.written.length === 0
      ? null
      : proven(sent.applied, x.slides, x.touched);
  const already = x.already.map((a) => {
    const [word, sign] = SHOWN[a.mark];
    const why = `since every word of the line is ${word}, which a line then shows without ${sign}`;
    return `- ${where(a.at)}: {${a.anchor}}: ${word} set on ${q(a.words)}: already so, ${why}: ${JSON.stringify(a.now)}`;
  });
  return [
    ...head,
    ...copiesHold(x),
    ...shown,
    ...(noted.length === 0
      ? []
      : ["Read otherwise than typed:", ...noted.map((n) => `- ${where(n.at)}: ${n.note}`)]),
    ...(["link", "arrow"] as const).flatMap((kind) => {
      const mine = left.filter((n) => n.left === kind);
      return mine.length === 0 ? [] : [LEFT[kind], ...mine.map((n) => `- ${where(n.at)}: ${n.note}`)];
    }),
    ...(already.length === 0
      ? []
      : ["Nothing to change, each line now as the file gives it:", ...already]),
    ...(x.stays.length === 0
      ? []
      : [
          "Colours these lines leave out stay as they are; for others write `words X` on the line:",
          ...x.stays.map((q) => `- ${where(q.at)}: ${q.why}`),
        ]),
    ...(refused.length === 0
      ? []
      : [
          "Not written, to fix and save again (a line you wrote stays as you wrote it; a line you deleted is back):",
          ...refused,
          ...(problems.some((p) => p.untaken !== undefined) ? newLines() : []),
        ]),
    ...(back.length === 0
      ? []
      : ["Not written and not kept, as a save reads none of these lines (the file is back as ao writes it there):", ...back]),
    ...(x.respelled.length === 0
      ? []
      : [
          "Written, with the file's own spacing (⍽ a no-break space):",
          ...x.respelled.map((r) => `- ${where(r.at)}: ${JSON.stringify(r.now)}`),
        ]),
    ...(x.empty.length === 0 ? [] : [EMPTY, ...toldOnce(x.empty)]),
    ...(x.flags.length === 0
      ? []
      : ["New ⚑ on the slides this save changed:", ...x.flags.map((f) => f.line)]),
    ...(x.unconfirmed.length === 0
      ? []
      : ["Not confirmed by the save's checks:", ...x.unconfirmed.map((u) => `- ${u}`)]),
    ...(proof === null ? [] : [proof]),
  ].join("\n");
}
