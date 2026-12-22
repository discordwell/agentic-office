// A PDF save's receipt in the folder's words: each line written, by file and line, with what the form made of it (its
// format, a total worked out again, a box of one choice unticked with it, a copy, a box that cannot show the whole
// value); each line not written with its whole reason; the signatures kept; what is proven unchanged; and, read last,
// what a viewer still draws wrong, with its fix. No anchor, draft, call or claim.
import type { PdfApplied } from "@agentic-office/contracts";
import { annotatedRevision } from "@agentic-office/contracts/pdf-view";
import {
  reasonWords,
  type FieldEntry,
  type Fill,
  type NoteChange,
  type Problem,
} from "@agentic-office/service/ao/pdf";
import { aloneOf, fillLines, named, nameOf, pageGone, short } from "./field-lines.ts";
import type { Kept } from "./lines.ts";
import type { Sent } from "./send.ts";
import { noteAt, placeAt, placeOf, sentFor, sentIn } from "./sent-lines.ts";
import { pagesWord, type PagesNow } from "./pages-now.ts";
import { stampLines } from "./stamp-lines.ts";
import { LISTED, toldAlike, type Line } from "./told-alike.ts";

export interface SaveFacts {
  readonly name: string;
  readonly fills: Sent<Fill>;
  readonly notes: Sent<NoteChange>;
  readonly stamps: Sent<NoteChange>;
  readonly problems: readonly Problem[];
  /** Field lines the agent's fields.md no longer holds. */
  readonly gone: number;
  readonly entries: readonly FieldEntry[];
  /** The line of fields.md or notes.md that holds `{anchor}` as the save leaves the file. */
  readonly lineOf: Kept["lineOf"];
  /** Where a line of the agent's not written stands as the save leaves its file, with its words. */
  readonly laid: Kept["laid"];
  /** The name new notes carry; "" for none. */
  readonly author: string;
  /** Where each page went when the save then changed the pages, which writes the file whole; null when it did not. */
  readonly now: PagesNow | null;
  /** The pages whose printed words the save changed before these, from 1, with the file written whole. */
  readonly worded: readonly number[];
}

const CHANGE = {
  added: "added",
  replied: "added as a reply",
  changed: "changed",
  removed: "removed",
} as const;

/**
 * What the saved file keeps of the values and notes this save replaced or removed: one stays readable in an earlier
 * revision of a signed file, which its signature covers, or of one that did not read back the same written whole, and
 * the user is to know which values those are.
 */
function historyLines(f: SaveFacts, last: PdfApplied): string[] {
  // A file written whole keeps nothing replaced, as the receipt's first line says.
  if (last.withdrawn === null || last.withdrawn === "dropped" || f.now !== null) return [];
  const replaced = [...(f.fills.applied?.replaced ?? []), ...(f.notes.applied?.replaced ?? [])];
  const notes = (f.notes.applied?.annotations ?? []).some(
    (n) => n.change === "changed" || n.change === "removed",
  );
  const answers = (f.notes.applied?.answers ?? []).some((x) => x.change !== "added");
  const what = [
    ...(replaced.length === 0
      ? []
      : [`the earlier values of ${[...new Set(replaced)].map((a) => named(f, a)).join("; ")}`]),
    ...(notes ? ["the earlier text of the notes you changed or removed"] : []),
    ...(answers ? ["the answers you changed in the page or took out of it"] : []),
    ...((f.stamps.applied?.stamps ?? []).some(
      (s) => (s.change === "removed" && s.pages.length > 0) || s.inPlace.length > 0,
    )
      ? ["the stamps you took out or changed"]
      : []),
  ].join(", and ");
  const why =
    last.withdrawn === "kept_signed"
      ? "the file is signed, and a signature covers its earlier revisions"
      : "the file did not read back the same when written whole, so this save added a revision instead";
  return [`History: ${why}, so ${what} can still be read from the file: say so in your reply.`];
}

/** The line a value in a printed place came from: its fields.md line, or the notes.md line that names the place. */
function placeLine(f: SaveFacts, anchor: string, s: NoteChange | undefined): string {
  if (s === undefined || s.file === "fields.md") return named(f, anchor);
  const e = f.entries.find((x) => x.anchor === anchor);
  return `${placeAt(f, anchor, s)} ${short(e?.name ?? anchor)}`;
}

function noteLines(f: SaveFacts, a: PdfApplied): string[] {
  const sents = sentFor(f, a);
  const added = a.annotations.some(
    (n, i) => (n.change === "added" || n.change === "replied") && placeOf(f, sents[i]) === null,
  );
  const signed = !added
    ? []
    : [
        f.author === ""
          ? "The new notes carry no author's name; a save's --author \"<name>\" signs them."
          : `The new notes are signed "${f.author}".`,
      ];
  return [
    ...toldAlike(a.annotations.map((n, i): Line => {
      const sent = sents[i];
      const place = n.place === null ? "" : `; ${n.place}`;
      const anchor = placeOf(f, sent);
      if (anchor !== null)
        return { text: `${placeLine(f, anchor, sent)}: ${placeValues(f, anchor, n)}${place}`, like: null, page: n.page };
      const where = `on ${pagesWord([n.page], f.now)}${n.on === null ? "" : `, on ${short(n.on)}`}`;
      // A removed note by whose it was and how it began, so each of several taken out is known.
      const whose = sent?.author === undefined ? "" : `, ${sent.author}'s`;
      const words = (n.text ?? "").trim() === "" ? "" : `: "${short(n.text ?? "")}"`;
      const gone = n.change === "removed" ? `${whose}${words}` : "";
      const a = /^[aeiou]/u.test(n.kind) ? "an" : "a";
      const text = `${sent === undefined ? "notes.md" : noteAt(f, n.anchor)}: ${a} ${n.kind} ${CHANGE[n.change]} ${where}${gone}${place}`;
      return { text, like: n.change === "added" ? `${n.kind}${place}` : null, page: n.page };
    }), f.now, "notes.md", "added"),
    // An answer written into the page, by the line that wrote it.
    ...a.answers.map(
      (x) =>
        `${placeLine(f, x.place, sentIn(f, x.place))}: ${placeValues(f, x.place, x)}${x.laid === null ? "" : `; ${x.laid}`}`,
    ),
    ...signed,
  ];
}

/** A printed place's value before and after a save wrote, changed or took out the answer or the note written in it. */
function placeValues(
  f: SaveFacts,
  anchor: string,
  n: { readonly change: string; readonly text: string | null },
): string {
  const e = f.entries.find((x) => x.anchor === anchor);
  const box = e?.kind === "box";
  const was = box ? (e.value === "" ? "unchecked" : e.value) : `"${short(e?.value ?? "")}"`;
  const now =
    n.change === "removed"
      ? box
        ? "unchecked"
        : '""'
      : box
        ? "checked"
        : `"${short(n.text ?? "")}"`;
  return `${was} → ${now}`;
}

/**
 * A line not written, by its number as the save leaves its file; a notes.md line with no anchor quotes its first words
 * too, as the number is all that names it.
 */
function whereNow(f: SaveFacts, x: Pick<Problem, "file" | "line" | "name">): string {
  const now = x.line === null ? null : f.laid(x.file, x.line);
  const line = now?.line ?? x.line;
  const words =
    now === null || x.file !== "notes.md" || now.text.startsWith("{") ? "" : ` (\`${short(now.text)}\`)`;
  return `${x.file}${line === null ? "" : ` line ${line}${words}`} ${x.name}`;
}

/** Why a line was held back by the refusal of `by`: a stamp of a write that goes whole, or a note being moved. */
function heldWhy(f: SaveFacts, item: NoteChange, by: NoteChange): string {
  const at = by.line === null ? null : (f.laid(by.file, by.line)?.line ?? by.line);
  const line = at === null ? `the taking out of "${by.name}"` : `line ${at}`;
  if (item.item.remove !== undefined && by.item.stamp === undefined)
    return `not removed, as ${line} writes its text again and was not written: the note stays, its line back in notes.md; delete it again when you fix ${line}`;
  return `not written: a save prints its stamps together or not at all, and ${line} was refused`;
}

/** Each line not written, with why; many that one reason holds back, as a signature does all, are named in one line. */
function forOneReason(lines: readonly { readonly where: string; readonly why: string }[]): string[] {
  const by = Map.groupBy(lines, (l) => l.why);
  return lines.flatMap((l) => {
    const all = by.get(l.why) ?? [];
    if (all.length <= LISTED) return [`  ${l.where}: ${l.why}.`];
    return l === all[0] ? [`  ${all.map((x) => x.where).join("; ")}: ${l.why}.`] : [];
  });
}

function problemLines(f: SaveFacts): string[] {
  const refused = [
    ...f.fills.refused.map((r) => ({
      where: named(f, r.item.entry.anchor),
      why: reasonWords(r.reason, nameOf(f), r.engine),
    })),
    ...[...f.notes.refused, ...f.stamps.refused].map((r) => ({
      where: whereNow(f, r.item),
      why: r.by === null ? reasonWords(r.reason, nameOf(f), r.engine) : heldWhy(f, r.item, r.by),
    })),
  ];
  const lines = [
    ...f.problems.map((p) => ({
      where: whereNow(f, p),
      why: p.why,
    })),
    ...refused,
  ];
  return lines.length === 0 ? [] : ["Not written:", ...forOneReason(lines)];
}

const KIND: Readonly<Record<string, string>> = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights signature",
};

/**
 * `open`: lines the save did not write, or values left to fix, after which nothing is said to be done. Where the pages
 * changed after these writes, what they proved unchanged is not said of the file, nor of a page with new words.
 */
function keptLines(a: PdfApplied, alone: number, open: boolean, f: SaveFacts): string[] {
  const sigs = a.signatures.map((s) => {
    const by = s.signer === null ? "" : ` by "${s.signer}"`;
    const state =
      s.state === "bytes_unchanged" ? "its signed bytes are unchanged" : "it is not in the copy";
    const lock = s.locks
      ? " No field its lock names changed; a strict validator such as pyHanko 0.38 still rates any revision added after a field lock as a change beyond form filling."
      : "";
    const noted = s.annotated ? annotatedRevision(s.kind) : null;
    const strict = noted === null ? "" : ` But ${noted}.`;
    if (s.kind === "usage_rights" && a.secondLayer.state === "taken_out")
      return `The usage rights signature${by} is taken out with the XFA layer: the form no longer carries Reader's extended rights.`;
    return `The ${KIND[s.kind] ?? s.kind}${by} allows this, and ${state}.${lock}${strict}`;
  });
  const layer =
    a.secondLayer.state === "taken_out"
      ? " The form's XFA layer is taken out, since its XFA data had no place for a value written: Acrobat and Reader now draw the form's fields, as every other viewer does."
      : a.secondLayer.state !== "in_step"
        ? ""
        : alone === 0
          ? " The form's second (XFA) layer is kept in step."
          : a.secondLayer.fields > 0
            ? " The form's second (XFA) layer is kept in step for the other fields."
            : "";
  const all = a.readBack.pdfium === a.readBack.of && a.readBack.pdfjs === a.readBack.of;
  // A form that computes fields this save did not is not whole, whatever the read-back says.
  const whole = !all
    ? ""
    : a.notComputed.length > 0
      ? ", as written; the fields above that the form computes are not"
      : open
        ? ", as written"
        : ", as written: the file shows these values, and nothing more needs checking";
  const read =
    a.readBack.of === 0
      ? []
      : [
          `Read back by PDFium and PDF.js: ${a.readBack.pdfium} and ${a.readBack.pdfjs} of ${a.readBack.of}${whole}.${layer}`,
        ];
  // Every page proven unchanged is "the pages' content"; else the pages that are.
  const surfaces = a.surfaces.flatMap((s) =>
    "page" in s.surface ? [{ page: s.surface.page, kept: s.state === "proven_unchanged" && !f.worded.includes(s.surface.page) }] : [],
  );
  const proven = surfaces.flatMap((s) => (s.kept ? [s.page] : []));
  const pages =
    proven.length === 0
      ? []
      : [
          proven.length === surfaces.length
            ? "the pages' content"
            : `the content of ${pagesWord(proven, null)}`,
        ];
  // A file with no other field has none to name.
  const named = a.surfaces.flatMap((s) =>
    "named" in s.surface && s.state === "proven_unchanged" && s.surface.count !== 0
      ? [
          s.surface.named === "fields"
            ? `the ${s.surface.count ?? "other"} fields not named`
            : s.surface.named === "notes"
              ? `${s.surface.count === 1 ? "the note" : "the notes"} already in the file`
              : `the ${s.surface.named.replace("_", " ")}`,
        ]
      : [],
  );
  const same = f.now !== null ? [] : [...pages, ...named];
  return [
    ...sigs,
    ...read,
    ...(same.length === 0 ? [] : [`Proven unchanged: ${same.join(", ")}.`]),
  ];
}

const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/**
 * The receipt's first line: what was saved and where it went in the file, or why nothing was; none where the save wrote
 * new words or pages alone, which their own lines say.
 */
function headLine(f: SaveFacts, last: PdfApplied | undefined, asked: boolean): string[] {
  if (last === undefined && (f.worded.length > 0 || f.now !== null)) return [];
  if (last === undefined)
    return [
      asked
        ? `Not saved: no line of ${f.name}'s folder could be written, and the file is as it was.`
        : `Nothing was written: no line of ${f.name}'s folder asks for a change.`,
    ];
  const fields = f.fills.applied?.fields.filter((x) => !x.skipped).length ?? 0;
  const applied = f.notes.applied;
  const all = (applied?.annotations.length ?? 0) + (applied?.answers.length ?? 0);
  const places = f.notes.sent.slice(0, all).filter((s) => s.place !== null).length;
  // A stamp whose pages already read as asked printed nothing.
  const stamps = (f.stamps.applied?.stamps ?? []).filter((s) => s.pages.length > 0).length;
  const what =
    [
      fields > 0 ? counted(fields, "field") : "",
      places > 0 ? counted(places, "printed place") : "",
      all > places ? counted(all - places, "note") : "",
      stamps > 0 ? counted(stamps, "stamp") : "",
    ]
      .filter((x) => x !== "")
      .join(" and ") || "nothing new";
  // A save that folds the earlier saves of ours keeps what stood before the first of them: the file as it came in, or as
  // a save that replaced something or changed its pages wrote it whole, so the receipt speaks of the bytes alone.
  const where =
    f.now !== null
      ? "before the pages were put in the order above; the page numbers below are the file's as it is now"
      : last.write === "compacted"
        ? "with the file written whole from what it holds now, so no earlier value or note text that this save or an earlier one replaced or removed stays in it"
        : f.worded.length > 0
          ? "in one revision added to the file with its new words"
          : last.folded
            ? "in one revision that takes in your earlier saves' own, with the bytes before it unchanged"
            : `in one revision added after the file's first ${last.written?.prefixBytes.toLocaleString("en-US") ?? "?"} bytes, which are unchanged`;
  return [`Saved ${f.name}: ${what}, ${where}.`];
}

/**
 * What a viewer still draws wrong in the saved file, each field by its line, with the fix the folder can make, fields
 * an earlier save wrote included: a receipt that says nothing more needs checking ends the work.
 */
function leftLines(f: SaveFacts, a: PdfApplied): string[] {
  const stays = (anchor: string): boolean => pageGone(f, anchor) === null;
  const preview = [
    ...a.overRules.filter(stays).map((x) => `${named(f, x)} (a line of it over a rule printed across the box)`),
    ...a.underPrint.filter(stays).map((x) => `${named(f, x)} (its first line over the words printed in the box)`),
  ];
  // A cut of a field this save did not write is one an earlier save sized: no line above names it.
  const now = new Set<string>(a.fields.filter((x) => !x.skipped).map((x) => x.anchor));
  const cuts = a.cut.filter((c) => stays(c.anchor));
  const cut = [...new Set(cuts.filter((c) => now.has(c.anchor)).map((c) => c.anchor))].map((x) =>
    named(f, x),
  );
  const before = cuts
    .filter((c) => !now.has(c.anchor))
    .map((c) => `${named(f, c.anchor)} (${c.what})`);
  return [
    ...(preview.length === 0
      ? []
      : [
          `Left to fix in Preview, which lays a several-line value out itself from the top of its box: ${preview.join("; ")}. In fields.md write each value again starting with \\n, with \\n at each line break and not " / ", and save: Preview then starts it a line lower.`,
        ]),
    ...(before.length === 0
      ? []
      : [
          `Left to fix in Preview, from an earlier save: ${before.join("; ")}. Write each again in two saves, since a save skips an unchanged value: empty it in fields.md and save, then write it back and save; that save sizes it for Preview, or says what it still cuts.`,
        ]),
    ...(cut.length === 0
      ? []
      : [
          `Left to fix: ${cut.join("; ")}: its box does not show the whole value, as its line above says. Write it shorter in fields.md and save only where that keeps every date, amount and name it gives; else say in your reply what is cut off.`,
        ]),
  ];
}

export interface PdfReceipt {
  readonly text: string;
  /** What a viewer still draws wrong, with its fix: printed after all else the save says, so it is read last. */
  readonly left: readonly string[];
}

export function pdfReceipt(f: SaveFacts): PdfReceipt {
  const applied = [f.fills.applied, f.notes.applied, f.stamps.applied].filter((a) => a !== null);
  const last = applied.at(-1);
  const refused = f.fills.refused.length + f.notes.refused.length + f.stamps.refused.length;
  const asked = f.problems.length + refused > 0;
  const left = last === undefined ? [] : leftLines(f, last);
  const head = headLine(f, last, asked);
  const gone =
    f.gone === 0
      ? []
      : [
          `${counted(f.gone, "field line")} gone from fields.md changed nothing; the folder holds them again.`,
        ];
  const alone = f.fills.applied === null ? 0 : aloneOf(f, f.fills.applied).length;
  const text = [
    ...head,
    ...(f.fills.applied === null ? [] : fillLines(f, f.fills.applied)),
    ...(f.notes.applied === null ? [] : noteLines(f, f.notes.applied)),
    ...stampLines(f.stamps, f.now),
    ...(last === undefined ? [] : historyLines(f, last)),
    ...problemLines(f),
    ...gone,
    ...(last === undefined ? [] : keptLines(last, alone, asked || left.length > 0 || f.now !== null, f)),
  ].join("\n");
  return { text, left };
}
