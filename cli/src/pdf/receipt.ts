// A PDF save's receipt in the folder's words: each line written, by file and line, with what the form made of it (its
// format, a total worked out again, a box of one choice unticked with it, a copy, a box that cannot show the whole
// value); each line not written with its whole reason; the signatures kept; what is proven unchanged; and, read last,
// what a viewer still draws wrong, with its fix. No anchor, draft, call or claim.
import type { PdfApplied } from "@agentic-office/contracts";
import { annotatedRevision, ONE_LAYER } from "@agentic-office/contracts/pdf-view";
import { AO_AUTHOR } from "@agentic-office/host/session";
import {
  reasonWords,
  type FieldEntry,
  type Fill,
  type NoteChange,
  type Problem,
} from "@agentic-office/service/ao/pdf";
import type { Kept } from "./lines.ts";
import type { Sent } from "./send.ts";
import { pagesWord, stampLines } from "./stamp-lines.ts";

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
}

const short = (s: string): string => (s.length <= 48 ? s : `${s.slice(0, 47).trimEnd()}…`);
/** A shown value in the folder's words: text in quotes, a box as its word. */
const shown = (v: string): string =>
  v === "empty" || v === "none chosen" ? '""' : v === "not checked" ? "unchecked" : v;

function named(f: SaveFacts, anchor: string): string {
  const e = f.entries.find((x) => x.anchor === anchor);
  const line = f.lineOf("fields.md", anchor);
  // A field whose label is uncertain and whose tooltip says other words is named by its tooltip first.
  const name = e?.tooltip === undefined ? short(e?.name ?? anchor) : `${short(e.tooltip)} (printed: ${short(e.name)})`;
  return `${line === null ? "fields.md" : `fields.md line ${line}`} ${name}`;
}

const nameOf = (f: SaveFacts) => (anchor: string) => named(f, anchor);

/** The repairs that change how a value reads: a choice's word or a box's word is the value as written. */
const RESHAPED: ReadonlySet<string> = new Set(["format_applied", "mask_applied", "comb_stripped"]);

const TELL = "say so in your reply";
/** The least text size a filled value reads well at in print: a default, inferred from common fine-print floors. */
const READABLE = 6;

/**
 * What the form made of one written field: a repair of the value, a cut, a smaller size. A field left `empty` draws
 * nothing, so no size or place of a drawn value is said of it.
 */
function fieldNotes(a: PdfApplied, anchor: string, empty: boolean): string[] {
  const repaired = a.notes.flatMap((n) =>
    "note" in n &&
    n.note === "pdf_repaired" &&
    RESHAPED.has(n.rule) &&
    n.target.replace(/^\{|\}$/gu, "") === anchor
      ? [`written as the form takes it, from "${n.sent}"`]
      : [],
  );
  const script = a.notes.some(
    (n) => "note" in n && n.note === "format_not_run" && n.field === anchor,
  )
    ? [
        "its format is a script, which this save did not run: its box shows the value as written, and a viewer that runs the form's scripts may show it otherwise",
      ]
    : [];
  const cut = a.cut.filter((c) => c.anchor === anchor).map((c) => c.what);
  const every = cut.length === 0 ? " in every viewer" : "";
  // A change beyond the value asked for, such as a box set to wrap, is the user's to know, so each one is said. A value
  // a point or more under the text printed level with it says why.
  const beside = a.belowPrinted.find((b) => b.anchor === anchor);
  const level =
    beside === undefined ? "" : `, under the ${beside.printed} pt text printed beside it`;
  const why =
    beside === undefined
      ? ""
      : `${level}: its box, ${beside.width.toFixed(1)} by ${beside.height.toFixed(1)} pt, shows no larger size whole in every viewer`;
  // Each size is said against the form's own, which an earlier save may have stored smaller (r.form).
  const resized = a.resized
    .filter((r) => r.anchor === anchor)
    .map((r) => {
      const form = r.form ?? r.from;
      if (Math.abs(r.to - form) <= 0.05)
        return `text size set back to ${form > 0 ? `the form's ${form} pt` : "automatic, as the form sets it"}${level}`;
      const than =
        form > 0 ? `smaller than the form's ${form} pt` : "in place of the form's automatic size";
      const small =
        r.to < READABLE ? `, below ${READABLE} pt, too small to read well on paper` : "";
      return `drawn at ${r.to} pt to fit${small}, ${than}${why}: ${TELL}`;
    });
  const formSize =
    beside === undefined || resized.length > 0
      ? []
      : [`drawn at ${beside.size} pt as the form sets it${level}`];
  const wrapped = a.wrapped
    .filter((r) => r.anchor === anchor)
    .map(
      (r) =>
        `a box of one line that no readable size showed it in, now set to wrap: ${r.lines} lines at ${r.size} pt${every}, a change to the form itself: ${TELL}`,
    );
  const widened = a.widened
    .filter((r) => r.anchor === anchor)
    .map((r) => {
      const wide =
        r.to > r.from + 0.05 ? `from ${r.from.toFixed(1)} to ${r.to.toFixed(1)} pt wide` : "";
      const tall =
        r.toHeight > r.fromHeight + 0.05
          ? `from ${r.fromHeight.toFixed(1)} to ${r.toHeight.toFixed(1)} pt tall`
          : "";
      const how = [wide, tall].filter((x) => x !== "").join(" and ");
      return `its box ${wide === "" ? "grown" : "widened"} within the printed cell it sits in, ${how}, so it shows${every === "" ? " more of it" : every}, a change to the form itself: ${TELL}`;
    });
  // PDFKit (Preview) lays a several-line value out itself from the box's top, whatever the appearance draws; only a
  // value that starts with a line break starts below the words there.
  const under = a.underPrint.some((x) => x === anchor)
    ? [
        "drawn below the words printed in its box; a viewer that lays the value out itself from the box's top, as Preview does, sets its first line over them unless the value starts with \\n",
      ]
    : [];
  const ruled = a.overRules.some((x) => x === anchor)
    ? [
        "drawn between the rules printed across its box; Preview lays the value out itself from the box's top and draws a line of it over one of those rules; a value that starts with \\n starts a line lower there",
      ]
    : [];
  if (empty) return [...repaired, ...script, ...widened, ...wrapped];
  return [
    ...repaired,
    ...script,
    ...widened,
    ...resized,
    ...formSize,
    ...wrapped,
    ...under,
    ...ruled,
    ...cut,
  ];
}

function fillLines(f: SaveFacts, a: PdfApplied): string[] {
  const out: string[] = [];
  for (const x of a.fields) {
    if (x.skipped) continue;
    const notes = fieldNotes(a, x.anchor, shown(x.after) === '""');
    out.push(
      `${named(f, x.anchor)}: ${shown(x.before)} → ${shown(x.after)}${notes.length === 0 ? "" : `; ${notes.join("; ")}`}`,
    );
    const base = new Map(f.entries.map((e) => [e.anchor, e.value] as const));
    for (const s of a.shared.filter((y) => y.of === x.anchor)) {
      const after = shown(s.after);
      if (s.readOnly) out.push(`  the form copies it to ${named(f, s.anchor)} on page ${s.page}`);
      else if (after.replace(/^"|"$/gu, "") !== (base.get(s.anchor) ?? ""))
        out.push(`  with it, ${named(f, s.anchor)} is now ${after}`);
    }
  }
  for (const c of a.computed)
    out.push(`${named(f, c.anchor)}, computed again: ${c.before} → ${c.after}`);
  for (const c of a.notComputed)
    out.push(
      `${named(f, c.anchor)}: the form computes it with a script, which this save did not run: a viewer that runs the form's scripts fills it in, and one that does not shows ${shown(c.shown) === '""' ? "it blank" : shown(c.shown)}`,
    );
  const listed = new Set<string>(a.shared.map((s) => s.anchor));
  for (const x of f.fills.folded.filter((y) => !listed.has(y.item.entry.anchor)))
    out.push(
      `${named(f, x.item.entry.anchor)}: unticked by the tick of fields.md line ${x.with.line}, one choice`,
    );
  const alone = aloneOf(f, a);
  if (alone.length > 0 && a.secondLayer.state !== "taken_out")
    out.push(
      `Kept only in the form's AcroForm layer, since its XFA data has no place for them: ${alone.map((x) => named(f, x)).join("; ")}. Acrobat and Reader draw this form from its XFA layer and will not show them; every other viewer does. The layer stays since the form's own scripts compute or check its values.`,
    );
  return out;
}

/** The written fields a hybrid form's XFA data has no place for. */
const aloneOf = (f: SaveFacts, a: PdfApplied): string[] =>
  a.fields.flatMap((x) =>
    !x.skipped && f.entries.find((e) => e.anchor === x.anchor)?.prefix.includes(ONE_LAYER) === true
      ? [x.anchor]
      : [],
  );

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
  if (last.withdrawn === null || last.withdrawn === "dropped") return [];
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

/** The printed place a line writes a value in: a fields.md line's own, or the one a notes.md line names. */
function placeOf(f: SaveFacts, s: NoteChange | undefined): string | null {
  const field = s?.item.field;
  if (s === undefined || s.place !== null || field === undefined) return s?.place ?? null;
  return f.entries.some((e) => e.anchor === field && e.place !== undefined) ? field : null;
}

/** The line a value in a printed place came from: its fields.md line, or the notes.md line that names the place. */
function placeLine(f: SaveFacts, anchor: string, s: NoteChange | undefined): string {
  if (s === undefined || s.file === "fields.md") return named(f, anchor);
  const e = f.entries.find((x) => x.anchor === anchor);
  return `notes.md${s.line === null ? "" : ` line ${s.line}`} ${short(e?.name ?? anchor)}`;
}

/** The line that wrote the value of a printed place, named by its anchor. */
const sentIn = (f: SaveFacts, anchor: string): NoteChange | undefined =>
  f.notes.sent.find((s) => placeOf(f, s) === anchor);

/**
 * The line each note the save wrote answers: a value in a printed place by the place's anchor, a change or a removal
 * by the note's, a new note or reply in its turn. The notes come back in the file's order, not the lines'.
 */
function sentFor(f: SaveFacts, a: PdfApplied): (NoteChange | undefined)[] {
  const sent = f.notes.sent;
  const fresh = sent.filter(
    (s) => placeOf(f, s) === null && s.item.note !== undefined && s.item.change === undefined,
  );
  let k = 0;
  return a.annotations.map((n) => {
    const on = /^\{([^}\s]+)\}/u.exec(n.on ?? "")?.[1];
    const byPlace = on === undefined ? undefined : sentIn(f, on);
    const byNote = sent.find((s) => s.item.change === n.anchor || s.item.remove === n.anchor);
    const added = n.change === "added" || n.change === "replied";
    return byPlace ?? byNote ?? (added ? fresh[k++] : undefined);
  });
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
          : f.author === AO_AUTHOR
            ? `The new notes are signed "${AO_AUTHOR}", as this session's other changes are; a save's --author "<name>" signs them as the person you work for.`
            : `The new notes are signed "${f.author}".`,
      ];
  return [
    ...a.annotations.map((n, i) => {
      const sent = sents[i];
      const line = sent === undefined ? null : f.lineOf("notes.md", n.anchor);
      const place = n.place === null ? "" : `; ${n.place}`;
      const anchor = placeOf(f, sent);
      if (anchor !== null)
        return `${placeLine(f, anchor, sent)}: ${placeValues(f, anchor, n)}${place}`;
      const where = n.on === null ? `on page ${n.page}` : `on page ${n.page}, on ${short(n.on)}`;
      // A removed note by whose it was and how it began, so each of several taken out is known.
      const whose = sent?.author === undefined ? "" : `, ${sent.author}'s`;
      const gone = n.change === "removed" ? `${whose}: "${short(n.text ?? "")}"` : "";
      return `notes.md${line === null ? "" : ` line ${line}`}: a ${n.kind} ${CHANGE[n.change]} ${where}${gone}${place}`;
    }),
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
  return lines.length === 0 ? [] : ["Not written:", ...lines.map((x) => `  ${x.where}: ${x.why}.`)];
}

const KIND: Readonly<Record<string, string>> = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights signature",
};

/** `open`: lines the save did not write, or values left to fix, after which nothing is said to be done. */
function keptLines(a: PdfApplied, alone: number, open: boolean): string[] {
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
    "page" in s.surface ? [{ page: s.surface.page, kept: s.state === "proven_unchanged" }] : [],
  );
  const proven = surfaces.flatMap((s) => (s.kept ? [s.page] : []));
  const pages =
    proven.length === 0
      ? []
      : [
          proven.length === surfaces.length
            ? "the pages' content"
            : `the content of ${pagesWord(proven)}`,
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
  const same = [...pages, ...named];
  return [
    ...sigs,
    ...read,
    ...(same.length === 0 ? [] : [`Proven unchanged: ${same.join(", ")}.`]),
  ];
}

const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The receipt's first line: what was saved and where it went in the file, or why nothing was. */
function headLine(f: SaveFacts, last: PdfApplied | undefined, asked: boolean): string {
  if (last === undefined)
    return asked
      ? `Not saved: no line of ${f.name}'s folder could be written, and the file is as it was.`
      : `Nothing was written: no line of ${f.name}'s folder asks for a change.`;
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
  // A save that folds the earlier saves of ours keeps the file as it came in, not the file it started from; one that
  // replaced or removed something writes it whole.
  const where =
    last.write === "compacted"
      ? "with the file written whole as one revision, so no earlier value or note text that this save or an earlier one replaced or removed stays in it"
      : last.folded
        ? "with your earlier saves in one revision after the file as it came in, which is unchanged"
        : `in one revision added after the file's first ${last.written?.prefixBytes.toLocaleString("en-US") ?? "?"} bytes, which are unchanged`;
  return `Saved ${f.name}: ${what}, ${where}.`;
}

/**
 * What a viewer still draws wrong in the saved file, each field by its line, with the fix the folder can make, fields
 * an earlier save wrote included: a receipt that says nothing more needs checking ends the work.
 */
function leftLines(f: SaveFacts, a: PdfApplied): string[] {
  const preview = [
    ...a.overRules.map((x) => `${named(f, x)} (a line of it over a rule printed across the box)`),
    ...a.underPrint.map((x) => `${named(f, x)} (its first line over the words printed in the box)`),
  ];
  // A cut of a field this save did not write is one an earlier save sized: no line above names it.
  const now = new Set<string>(a.fields.filter((x) => !x.skipped).map((x) => x.anchor));
  const cut = [...new Set(a.cut.filter((c) => now.has(c.anchor)).map((c) => c.anchor))].map((x) =>
    named(f, x),
  );
  const before = a.cut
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
    head,
    ...(f.fills.applied === null ? [] : fillLines(f, f.fills.applied)),
    ...(f.notes.applied === null ? [] : noteLines(f, f.notes.applied)),
    ...stampLines(f.stamps),
    ...(last === undefined ? [] : historyLines(f, last)),
    ...problemLines(f),
    ...gone,
    ...(last === undefined ? [] : keptLines(last, alone, asked || left.length > 0)),
  ].join("\n");
  return { text, left };
}
