// A PDF write's receipt as the model reads it: the outcome first and last, each field before and after with each copy
// the form shows of it, each box an earlier write sized that Preview cuts, what the tools computed and what they did
// not, the second layer, both readers' read-back, each signature, what is proven unchanged, and, when both readers
// read back every value and every box shows it whole, that nothing is left to verify by reading. In plain every field
// is named by its full name. Under a tight budget proven-unchanged surfaces go first, then notes, then before values;
// never the outcome, an anchor, a field's name and its value after, a computed or not-computed field, a signature, the
// read-back or the ledger line.
import type { ToolName } from "@agentic-office/tools";
import type { PdfReceiptNote } from "../pdf/receipt-notes.ts";
import type { PdfApplied, PdfSurfaceFact } from "../pdf/receipt.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { drop, keep, type Line } from "../results/text.ts";
import { changedSinceLines, plural, turnLine } from "../view/lines.ts";
import { count, fieldName, pt } from "./words.ts";

type Field = PdfApplied["fields"][number];
type Repaired = Extract<PdfReceiptNote, { note: "pdf_repaired" }>;
/**
 * Whether the value after already shows what is stored: text as typed, the digits a phone or ZIP field shows, a
 * choice's export, a state's words.
 */
function showsStored(f: Field): boolean {
  const typed = /^"(.*)"(?:, .*| \(.*\))?$/su.exec(f.after)?.[1] ?? f.after;
  return (
    f.stored === "" ||
    typed === f.stored.replace(/\r?\n/gu, " / ") ||
    (/^\d+$/u.test(f.stored) && typed.replace(/\D/gu, "") === f.stored) ||
    f.after.includes(`[${f.stored}]`) ||
    /^(?:checked|not checked|none chosen|empty)$/u.test(f.after)
  );
}

function writtenText(a: PdfApplied): string {
  if (a.write === "review_only") return "no byte of the file changed";
  const prefix =
    a.written === null
      ? ""
      : `; the file's first ${count(a.written.prefixBytes)} bytes are unchanged`;
  return a.write === "compacted"
    ? `the file was written again${prefix}`
    : `one revision added${prefix}`;
}

function firstLine(a: PdfApplied, tool: ToolName): string {
  const n =
    a.fields.length > 0 ? plural(a.fields.length, "field") : plural(a.asked.length, "change");
  return a.replayed
    ? `APPLIED ${tool} · replayed: this exact call was already applied as op ${a.asked[0]?.op ?? "?"}. Nothing new was written · draft ${a.draft.after}`
    : `APPLIED ${tool} · ${n} · draft ${a.draft.before} → ${a.draft.after} · ${writtenText(a)}`;
}

/**
 * What a viewer that runs no form script (Apple Preview) shows where the form's format shows `after`. A
 * button's state, "/Yes", is shown by its own appearance, not as text.
 */
const storedText = (stored: string): string =>
  stored.startsWith("/")
    ? `stored ${stored}`
    : `stored ${stored}, as viewers without form scripts show it`;

/** "(format_applied: sent "1240"; stored 1240.00, as...)", or nothing. */
function repairText(f: Field, repairs: readonly Repaired[]): string {
  const r = repairs.find((x) => x.target === f.anchor || x.target === f.fullName);
  const parts = [
    ...(r === undefined ? [] : [`${r.rule}: sent "${r.sent}"`]),
    ...(showsStored(f) ? [] : [storedText(f.stored)]),
  ];
  return parts.length === 0 ? "" : ` (${parts.join("; ")})`;
}

/**
 * Each field written with `f` through its XFA node, one line each, so no read is needed to see the copy. A field that
 * now shows f's value is the form's own copy, such as Part 14's name on the N-400, which Acrobat fills as Part 2 is
 * typed: the line says so in words a reply can repeat, since a reader of the changed page takes it for a field filled
 * unasked.
 */
const sharedLines = (a: PdfApplied, f: Field, arm: PdfViewSwitches): Line[] =>
  a.shared
    .filter((x) => x.of === f.anchor)
    .map((x) => {
      const where = `{${x.anchor}} ${fieldName(x, arm)} on page ${x.page}${x.readOnly ? ", read-only" : ""}`;
      return keep(
        x.after === f.after
          ? `  the form copies it by itself to ${where}, as Acrobat does on typing: not a field you filled`
          : `  also shows it: ${where}: ${x.after}`,
      );
    });

// Acrobat draws a form with an XFA packet from its template, so that line claims no more. An automatic size (0)
// reads "automatic". A size an earlier save stored is said against the form's own (r.form).
function resizedLines(a: PdfApplied, anchor: string): Line[] {
  const where =
    a.secondLayer.state === "in_step"
      ? "in viewers that draw the form's fields"
      : "in every viewer";
  const size = (n: number): string => (n === 0 ? "automatic" : `${pt(n)} pt`);
  return a.resized
    .filter((r) => r.anchor === anchor)
    .map((r) => {
      const name = `  text size in {${r.anchor}}`;
      const form = r.form ?? r.from;
      if (Math.abs(r.to - form) <= 0.05)
        return keep(`${name} set from ${size(r.from)} back to the form's ${size(form)}`);
      const set =
        r.from === r.to ? `kept at ${pt(r.to)} pt` : `set from ${size(r.from)} to ${pt(r.to)} pt`;
      const than = r.form === undefined ? "" : `, in place of the form's ${size(r.form)}`;
      return keep(`${name} ${set}${than} so the whole value shows ${where}`);
    });
}

function fieldLines(a: PdfApplied, arm: PdfViewSwitches): Line[] {
  const repairs = a.notes.filter((n): n is Repaired => "note" in n && n.note === "pdf_repaired");
  return a.fields.flatMap((f) => {
    const name = `{${f.anchor}} ${fieldName(f, arm)}`;
    if (f.skipped) return [keep(`${name}: already ${f.after}, skipped`)];
    const options = a.shared.filter((x) => x.of === f.anchor && x.after !== f.after);
    const shared =
      options.length === 0
        ? ""
        : ` · written with ${options.map((x) => `{${x.anchor}}`).join(", ")}, which share its XFA node`;
    return [
      keep(`${name}: ${f.before} → ${f.after}${repairText(f, repairs)}${shared}`),
      ...sharedLines(a, f, arm),
      ...a.cut
        .filter((c) => c.anchor === f.anchor)
        .map((c) => keep(`  the box does not show it all: ${c.what}`)),
      ...resizedLines(a, f.anchor),
      ...a.wrapped
        .filter((x) => x.anchor === f.anchor)
        .map((x) =>
          keep(
            `  a box of one line that no readable size showed the value in: it now wraps, and shows the value on ${plural(x.lines, "line")} at ${pt(x.size)} pt in every viewer`,
          ),
        ),
      ...a.restored
        .filter((x) => x.anchor === f.anchor)
        .map((x) =>
          keep(
            x.line
              ? "  its box is one line again, as the form had it"
              : "  its box is the size the form gave it again",
          ),
        ),
    ];
  });
}

/** A cut of a field this write did not draw: an earlier write sized it, and a write skips an unchanged value. */
function earlierCutLines(a: PdfApplied): Line[] {
  const drawn = new Set<string>(a.fields.filter((f) => !f.skipped).map((f) => f.anchor));
  return a.cut
    .filter((c) => !drawn.has(c.anchor))
    .map((c) =>
      keep(
        `{${c.anchor}}, sized by an earlier write: ${c.what}; fill it empty, then with its value again, and that write sizes it for Preview`,
      ),
    );
}

const anchors = (xs: readonly string[]): string =>
  xs.length < 2
    ? `{${xs[0] ?? ""}}`
    : `${xs
        .slice(0, -1)
        .map((x) => `{${x}}`)
        .join(", ")} and {${xs.at(-1) ?? ""}}`;

function computedLines(a: PdfApplied, arm: PdfViewSwitches): Line[] {
  return [
    ...a.computed.map((c) =>
      keep(
        `computed: {${c.anchor}} ${fieldName(c, arm)}: ${c.before} → ${c.after}${c.after === c.stored ? "" : ` (${storedText(c.stored)})`}`,
      ),
    ),
    ...a.notComputed.map((c) =>
      keep(
        `not computed: {${c.anchor}} ${fieldName(c, arm)}${c.reads.length === 0 ? "" : ` reads ${anchors(c.reads)}`}; its script was not run here and it still shows ${c.shown}. List it in doc_finish's unverified.`,
      ),
    ),
  ];
}

const KIND_WORDS = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights signature",
} as const;
const FAMILY_WORDS = {
  fill: "filling",
  annotate: "notes and highlights",
  pages: "page changes",
  text: "text changes",
  redact: "a redacted copy",
} as const;

function checkLines(a: PdfApplied): Line[] {
  const r = a.readBack;
  const drawn =
    a.drawnIn.length === 0 ? "" : ` · each drawn in its field's own font, ${a.drawnIn.join(", ")}`;
  return [
    ...(a.secondLayer.state === "none"
      ? []
      : [
          keep(
            a.secondLayer.state === "taken_out"
              ? "second layer: XFA taken out, so every viewer draws the form's fields"
              : `second layer: XFA data kept in step for ${a.secondLayer.fields} of ${a.secondLayer.fields} changed fields`,
          ),
        ]),
    ...(r.of === 0
      ? []
      : [keep(`read back: PDFium ${r.pdfium} of ${r.of} · PDF.js ${r.pdfjs} of ${r.of}${drawn}`)]),
    ...a.signatures.flatMap((s) => {
      const who = `the ${KIND_WORDS[s.kind]} by ${s.signer === null ? "an unnamed signer" : `"${s.signer}"`}`;
      if (s.state !== "bytes_unchanged")
        return [keep(`signature: ${who} is not in the new copy, which is unsigned`)];
      const noted = s.annotated ? annotatedRevision(s.kind) : null;
      return [
        keep(`signature: ${who} allows ${FAMILY_WORDS[s.family]}; its signed bytes are unchanged`),
        ...(s.locks ? [keep(LOCKED_REVISION)] : []),
        ...(noted === null ? [] : [keep(`  ${noted}`)]),
      ];
    }),
  ];
}

/**
 * What a strict validator says of a signature once the file gains a note. pyHanko 0.38.2's default policy explains no
 * page's /Annots change and no new comment, so it rates any writer's added notes OTHER and fails the DocMDP check,
 * even under a certification that allows notes. The usage rights signature is no form field, and pyHanko checks it
 * only as a detached signature.
 */
export function annotatedRevision(kind: PdfApplied["signatures"][number]["kind"]): string | null {
  if (kind === "usage_rights") return null;
  return kind === "certification"
    ? "a strict validator (pyHanko 0.38) now reports this certification's modification check failed (level OTHER): it counts no added note as allowed, though the certification allows notes"
    : "a strict validator (pyHanko 0.38) now rates this revision a change beyond form filling (level OTHER): it counts no added note as allowed";
}

// pyHanko 0.38.2's default policy rates a revision that only adds an /Info dictionary OTHER, a DocMDP failure, since it
// reads the locked fields' untouched appearance streams as updated.
const LOCKED_REVISION =
  "  no field its lock names changed; a strict validator such as pyHanko 0.38 still rates any revision added after a field lock, even one that changes no field, as a change beyond form filling (a DocMDP failure)";

function surfaceText(s: PdfSurfaceFact["surface"]): string {
  if ("page" in s) return `page ${s.page}`;
  const n = s.count;
  switch (s.named) {
    case "fields":
      return n === null
        ? "the fields you did not name"
        : `the ${plural(n, "field")} you did not name`;
    case "notes":
      return n === 1 ? "the note" : n === null ? "the notes" : `the ${plural(n, "note")}`;
    case "bookmarks":
      return n === 1 ? "the bookmark" : "the bookmarks";
    case "metadata":
      return "the metadata";
    case "second_layer":
      return "the second layer";
  }
}

/** Every page proven unchanged reads as "the pages' content"; a changed or unproven surface is named. */
function surfaceLines(a: PdfApplied): Line[] {
  const of = (state: PdfSurfaceFact["state"]): PdfSurfaceFact[] =>
    a.surfaces.filter((s) => s.state === state);
  const pages = a.surfaces.filter((s) => "page" in s.surface);
  const allPages = pages.length > 0 && pages.every((s) => s.state === "proven_unchanged");
  const unchanged = of("proven_unchanged").filter((s) => !(allPages && "page" in s.surface));
  const words = [
    ...(allPages ? ["the pages' content"] : []),
    ...unchanged.map((s) => surfaceText(s.surface)),
  ];
  return [
    ...(of("proven_changed").length === 0
      ? []
      : [
          drop(
            `proven changed: ${of("proven_changed")
              .map((s) => surfaceText(s.surface))
              .join(", ")}`,
            2,
          ),
        ]),
    ...(of("not_proven").length === 0
      ? []
      : [
          drop(
            `not proven unchanged: ${of("not_proven")
              .map((s) => surfaceText(s.surface))
              .join(", ")}`,
            2,
          ),
        ]),
    ...(words.length === 0 ? [] : [drop(`proven unchanged: ${words.join(", ")}`, 1)]),
  ];
}

/** What the saved file keeps of the earlier values and note text the turn replaced or removed. */
export const WITHDRAWN_WORDS: Readonly<Record<NonNullable<PdfApplied["withdrawn"]>, string>> = {
  dropped:
    "no earlier value or note text that you replaced or removed stays in the file: it is written whole",
  kept_signed:
    "the file is signed, so the save keeps every earlier revision, which a signature covers: the earlier values and note text you replaced or removed can still be read from them",
  kept: "the file did not read back the same written whole, so an earlier revision keeps the values and note text you replaced or removed: say so",
};

/** Each note the write added, changed or removed, with where it sits and its text. */
const noteLines = (a: PdfApplied): Line[] => [
  ...a.annotations.flatMap((n) => [
    keep(
      `${n.kind} ${n.change}: {${n.anchor}} on page ${n.page}${n.on === null ? "" : `, on ${n.on}`}${n.text === null ? "" : `: "${n.text}"`}`,
    ),
    ...(n.place === null ? [] : [keep(`  ${n.place}`)]),
  ]),
  ...(a.withdrawn === null ? [] : [keep(`history: ${WITHDRAWN_WORDS[a.withdrawn]}`)]),
];

/** Both readers read back every value written and every box shows its value whole: the lines above are the form. */
const agreed = (a: PdfApplied): boolean =>
  a.readBack.of > 0 &&
  a.readBack.pdfium === a.readBack.of &&
  a.readBack.pdfjs === a.readBack.of &&
  a.cut.length === 0;

/** The receipt's lines, for results/write.ts to fit to the budget. */
export function pdfAppliedLines(a: PdfApplied, tool: ToolName, arm: PdfViewSwitches): Line[] {
  return [
    keep(firstLine(a, tool)),
    ...fieldLines(a, arm),
    ...earlierCutLines(a),
    ...noteLines(a),
    ...computedLines(a, arm),
    ...checkLines(a),
    ...surfaceLines(a),
    ...changedSinceLines(a.changedSinceBase).map(keep),
    keep(turnLine(a.turn)),
    ...(agreed(a)
      ? [keep("the form now shows these values: nothing more to verify by reading")]
      : []),
    keep(`END applied · draft ${a.draft.after} · use base ${a.draft.after} for your next write`),
  ];
}
