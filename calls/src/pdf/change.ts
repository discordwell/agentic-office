// change, of a PDF: the edits made in the file by the session that ao's save goes through, and what is different in the
// file they give, read from it anew.
import type { PdfApplied } from "@agentic-office/contracts";
import { fieldEntry, lineNamed } from "@agentic-office/service/ao/pdf";
import { wholeOf } from "@agentic-office/service/core/pdf/notes";
import { fieldLine } from "@agentic-office/service/core/pdf/projection";
import { unsigned } from "@agentic-office/service/core/pdf/sig";
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import type { ChangeOptions, Note, Refusal, Refused } from "../types.ts";
import { changesOf } from "./compare.ts";
import { askedOf, type Fill } from "./edits.ts";
import { linesOf, unwritten } from "./lines.ts";
import { opened, type Opened, type PagesOf, type Read } from "./open.ts";
import { pagesTouched } from "./touched.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import { openTurn, type By, type PdfTurn } from "./session.ts";
import type { PdfChange, PdfChanged, PdfLine } from "./types.ts";

type Numbered = readonly (readonly [number, unknown])[];

const starts = (file: Uint8Array, head: Uint8Array): boolean => file.length >= head.length && head.every((b, i) => file[i] === b);

export async function changePdf(file: Uint8Array, edits: readonly unknown[], options: ChangeOptions): Promise<PdfChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  const { author, allOrNothing = true, breakSignature = false, now = new Date() } = options;
  const pagesOf: PagesOf = (doc) => pagesTouched(doc, edits);
  const first = await mended(file, pagesOf);
  if (!first.ok) return { ok: false, refused: [first.refused] };
  let { read } = first;
  const fixed = unwritten(read);
  if (fixed !== null && edits.length > 0) return { ok: false, refused: [refuse(null, "file_fixed", `Nothing is written into this file: ${fixed}`)] };
  const before = linesOf(read);
  let lines = before;
  const refused: Refusal[] = [];
  const told = (): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));
  let left: Numbered = [...edits.entries()];
  while (left.length > 0) {
    const asked = askedOf(left, read, lines);
    const made = asked.refused.length > 0 ? null : await written(file, read, asked.fills, { author, now });
    const why = made === null ? asked.refused : made.refused;
    if (breakSignature && read.model.signatures.length > 0 && why.some((r) => r.code === "signature_forbids")) {
      const bare = await withoutSignatures(read, pagesOf);
      if (bare !== null) {
        read = bare;
        lines = linesOf(read);
        continue;
      }
    }
    if (made !== null && why.length === 0) {
      const done = answer(file, before, made, asked.fills, left, told());
      return read.model.signatures.length < first.read.model.signatures.length ? { ...done, notes: [...done.notes, SIGNATURES_OUT] } : done;
    }
    refused.push(...why);
    if (allOrNothing || why.some((r) => r.edit === null)) return { ok: false, refused: told() };
    const not = new Set(why.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "pdf", file, changes: [], notes: [], refused: told(), written: "as_given" };
}

/** What a call as a whole asks that cannot be read: a program may be in no typed language. */
function callUnread(edits: unknown, options: unknown): Refusal | null {
  if (!Array.isArray(edits)) return refuse(null, "edits_unread", "`edits` is a list of edits");
  const { author, now } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if (typeof author !== "string") return refuse(null, "author_missing", "`author` is the name that the marks carry, or \"\" for none");
  if (now !== undefined && !(now instanceof Date && !Number.isNaN(now.getTime()))) return refuse(null, "date_unread", "`now` is a Date");
  return null;
}

/** The file read to be changed. One whose cross-reference viewers must mend first is written anew, whole, and gone on from. */
async function mended(file: Uint8Array, pagesOf: PagesOf): Promise<Opened> {
  const first = await opened(file, pagesOf);
  if (!first.ok || !first.read.doc.xref.repaired || first.read.model.signatures.length > 0) return first;
  const whole = await wholeOf(first.read.doc, first.read.model.formOwn);
  return whole === null ? first : opened(whole, pagesOf);
}

/** The file with its signatures taken out, for an edit that they do not allow; null where it cannot be written so. */
async function withoutSignatures({ doc, model }: Read, pagesOf: PagesOf): Promise<Read | null> {
  const bytes = await unsigned(doc, model);
  const again = bytes === null ? null : await opened(bytes, pagesOf);
  return again?.ok === true ? again.read : null;
}

const SIGNATURES_OUT: Note = {
  code: "signature_broken",
  line: null,
  said: "The file was signed, and no signature holds for the file with these changes: they are taken out of it, and their fields are empty.",
};

interface Made {
  readonly file: Uint8Array;
  /** The file the edits make, read. */
  readonly read: Read;
  readonly refused: readonly Refusal[];
  readonly applied: PdfApplied | null;
}

async function written(file: Uint8Array, read: Read, fills: readonly Fill[], by: By): Promise<Made> {
  const turn = openTurn(read, by);
  const sent = await sendFills(turn, read, fills);
  return { ...(sent.refused.length > 0 || sent.applied === null ? { file, read } : await turn.close()), ...sent };
}

async function sendFills(turn: PdfTurn, { model }: Read, fills: readonly Fill[]): Promise<Pick<Made, "refused" | "applied">> {
  if (fills.length === 0) return { refused: [], applied: null };
  const byAnchor = new Map((model.form?.fields ?? []).map((f) => [f.anchor, f] as const));
  // The session takes a new value only with the one it replaces, which this call has just read.
  const expect = ({ field }: Fill): object => {
    const had = fieldEntry(fieldLine(field, model, byAnchor, FB_VIEW))?.expect ?? null;
    return had === null ? {} : { expect: had };
  };
  const out = await turn.write("pdf.fill", { fields: fills.map((f) => ({ field: f.field.anchor, value: f.value, ...expect(f) })) });
  if (out.outcome === "applied") return { refused: [], applied: out };
  if (out.reason.code === "no_change") return { refused: [], applied: null };
  const at = lineNamed(out.reason, fills.map((f) => ({ field: f.field.anchor, note: null, quote: null })));
  return { refused: [refusalOf(at === null ? null : (fills[at]?.k ?? null), out.reason, namesOf(model.form?.fields ?? []))], applied: null };
}

/** What the call answers: what is different in the file it gives, each change with the edit that asked for it. */
function answer(file: Uint8Array, before: readonly PdfLine[], made: Made, fills: readonly Fill[], edits: Numbered, refused: readonly Refusal[]): PdfChanged {
  const after = made.file === file ? before : linesOf(made.read);
  const by = new Map(fills.map((f) => [f.line.line, f.k] as const));
  const changes = changesOf(before, after).map(({ change, pair }): PdfChange => {
    const edit = by.get(pair[0]?.line ?? "");
    return { ...change, ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  const idle = edits.filter(([k]) => !changes.some((c) => c.edit === k)).map(([k]): Note => ({ code: "nothing_to_change", line: null, said: `Edit ${k} changed nothing: the file has already what it asks for.` }));
  const same = changes.length === 0;
  return {
    ok: true,
    format: "pdf",
    file: same ? file : made.file,
    changes,
    notes: [...idle, ...(made.applied === null ? [] : fillNotes(made.applied, after))],
    refused,
    written: same ? "as_given" : starts(made.file, file) ? "added" : "whole",
  };
}

/** What a fill leaves that somebody should know of. */
function fillNotes(a: PdfApplied, after: readonly PdfLine[]): Note[] {
  const names = new Map([...a.fields, ...a.computed, ...a.shared, ...a.notComputed].map((f) => [f.anchor, f.fullName] as const));
  const note = (code: string, anchor: (typeof a.fields)[number]["anchor"], said: (name: string) => string): Note => {
    const name = names.get(anchor) ?? "";
    return { code, line: after.find((l) => l.field === name)?.line ?? null, said: said(name) };
  };
  return [
    ...a.cut.map((c) => note("value_cut", c.anchor, (n) => `"${n}" does not show the whole of its value: ${c.what}.`)),
    ...a.notComputed.map((c) => note("not_worked_out", c.anchor, (n) => `A script of the form works out "${n}" from what changed. No script is run here, so it stays "${c.shown.replace(/^"|"$/gu, "")}" until a viewer runs it.`)),
    ...(a.secondLayer.state === "taken_out"
      ? [{ code: "form_layer_taken_out", line: null, said: "The form kept its values in a second layer (XFA) too, which had no place for these: that layer is taken out, and every viewer shows the fields." }]
      : []),
  ];
}
