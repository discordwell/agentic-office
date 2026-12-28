// fields.md's lines: one form field a line in the projection's page and section order, `{anchor} label [facts]:
// value`. The save reads a line's value as what follows the line's own prefix as it was laid out, so a label that
// holds a colon or brackets reads the same. A box's value is a word, a choice is named by its shown word, and a field
// the save cannot write carries `cannot be filled` with why. A file with no fields lists the places its pages print
// for answers in the same form, each value the answer written into the page there or the note of ours typed in it; a
// form lists after its fields the places that hold such an answer.
import type { FieldLine, PdfFillValue, PdfProjection, PlaceView } from "@agentic-office/contracts";

/** How a line's value is sent: text, a box's word, one choice, several, or not at all. */
export type ValueKind = "text" | "box" | "one" | "several" | "fixed";

/** One field as fields.md lays it out, and what the save needs of it. */
export interface FieldEntry {
  readonly anchor: string;
  readonly fullName: string;
  /** The words a line names it by in a receipt: its label, else its full name. */
  readonly name: string;
  /** Its tooltip, where its label is uncertain and the tooltip says other words: a receipt names it by both. */
  readonly tooltip?: string;
  readonly page: number;
  /** `{anchor} label [facts]:`: what a line must keep for its value to be read. */
  readonly prefix: string;
  readonly value: string;
  readonly kind: ValueKind;
  /** The value now as the fill's guard reads it: a field that holds one takes no write without it. */
  readonly expect: string | boolean | null;
  /** Why the save cannot write it, in a receipt's words; null when it can. */
  readonly why: string | null;
  /** A place a page prints for an answer: the note of ours typed in it, null for an answer in the page, and its text. */
  readonly place?: { readonly note: string | null; readonly text: string };
}

export const lineOf = (f: Pick<FieldEntry, "prefix" | "value">): string =>
  f.value === "" ? f.prefix : `${f.prefix} ${f.value}`;

function kindOf(f: FieldLine): ValueKind | null {
  if (f.kind === "button") return null;
  if (f.kind === "checkbox") return "box";
  if (f.kind === "signature") return "fixed";
  if (f.kind.startsWith("one of")) return "one";
  return f.kind.startsWith("several of") ? "several" : "text";
}

/** The facts that keep a save from writing a field, worded for a receipt. */
function whyFixed(f: FieldLine): string | null {
  if (f.kind === "signature") return "it is a signature, which only a person signs";
  if (f.facts.includes("locked by a signature")) return "a signature on the file locks it";
  if (f.facts.includes("read-only")) return "it is read-only";
  const computed = f.facts.find(
    (x) => x.startsWith("computed by") || x.endsWith(", computed by the tools"),
  );
  if (computed !== undefined)
    return `the form computes it (${computed.replace(/, computed by the tools$/u, "")})`;
  return f.facts.find((x) => x.startsWith("not fillable here")) ?? null;
}

/** A choice by its shown word; a blank one prints as "", so it never reads as missing. */
const shownOf = (c: { readonly shown: string; readonly export: string }): string =>
  c.shown.trim() !== "" ? c.shown : c.export.trim() !== "" ? c.export : '""';

/** The kind's words in the brackets: a box and plain text need none. */
function kindWords(f: FieldLine, kind: ValueKind): string | null {
  if (kind === "box" || kind === "fixed") return kind === "fixed" ? "signature" : null;
  if (kind === "one" || kind === "several") {
    const list = f.choices.map(shownOf).join(" | ");
    const typed = f.kind.includes("or type") ? ", or type one" : "";
    return `${kind === "one" ? "one of" : "any of"}: ${list}${typed}`;
  }
  if (f.kind === "text") return null;
  const boxes = /^text in (\d+) boxes$/u.exec(f.kind);
  if (boxes !== null) return `${boxes[1] ?? ""} boxes`;
  return f.kind.replace(/^text, /u, "");
}

const unsure = (l: FieldLine["label"]): boolean => !l.sure || l.source === "name" || l.text === null;

/** What the projection says of the label: where it came from when that is not the printed words by the field. */
function labelNotes(f: FieldLine): string[] {
  const l = f.label;
  return [
    ...(unsure(l) ? ["label uncertain"] : []),
    ...(l.alsoTooltip === null ? [] : [`tooltip: "${l.alsoTooltip}"`]),
    ...(l.hint === null ? [] : [`printed in the box: "${l.hint}"`]),
    ...(l.source === "below" ? ["label printed below the line"] : []),
  ];
}

/** A text's line breaks as a line of fields.md holds them; a backslash of its own before one, or before an n, is written twice. */
const oneLine = (text: string): string => text.replace(/\r\n?/gu, "\n").replace(/\\+(?=[n\n])/gu, "$&$&").replaceAll("\n", "\\n");

/** What such a line holds, as the text it stands for; where the field has one line, `\n` is two characters of its own. */
export const manyLines = (line: string, multiline = true): string =>
  line.replace(/(\\+)n/gu, (_, s: string) => {
    const own = "\\".repeat(s.length >> 1);
    return s.length % 2 === 0 ? `${own}n` : multiline ? `${own}\n` : `${own}\\n`;
  });

/** The shown value as the line holds it: text unquoted, nothing for empty, a box as checked or unchecked. */
function valueOf(f: FieldLine, kind: ValueKind): string {
  if (f.text !== undefined) return oneLine(f.text);
  const s = f.shown;
  if (kind === "box") return s === "checked" ? "checked" : "unchecked";
  if (s === "empty" || s === "none chosen") return "";
  if (s.length >= 2 && s.startsWith('"') && s.endsWith('"')) return s.slice(1, -1);
  if (kind === "one") return s.replace(/ \[[^\]]*\]$/u, "");
  if (kind === "several")
    return s
      .split(", ")
      .map((x) => x.replace(/ \[[^\]]*\]$/u, ""))
      .join("; ");
  return s;
}

/** A field's own part of its full name: "Line1_Amount" of "form1[0].Page1[0].Line1_Amount[0]". */
const ownName = (full: string): string => (full.split(".").at(-1) ?? full).replace(/\[\d+\]$/u, "");

/** `named`: the line gives the field's full name too, since another of its section reads the same without it. */
export function fieldEntry(f: FieldLine, named = false): FieldEntry | null {
  const kind = kindOf(f);
  if (kind === null) return null;
  const why = whyFixed(f);
  const l = f.label;
  const told = unsure(l) && l.alsoTooltip !== null && l.text !== null;
  // A label the form prints with a colon at its end is named without it where a colon of the line's or the receipt's
  // own follows it, so neither reads "::"; before its facts it stays as printed.
  const printed = l.text ?? f.fullName;
  const name = printed.replace(/(?<=\S)\s*:$/u, "");
  const notes = [
    ...labelNotes(f),
    ...(named && f.label.text !== null ? [`field "${ownName(f.fullName)}"`] : []),
  ];
  const facts = [kindWords(f, kind), ...f.facts, ...(why === null ? [] : ["cannot be filled"])];
  const brackets = facts.filter((x) => x !== null);
  const label =
    notes.length > 0
      ? `${name} (${notes.join("; ")})`
      : brackets.length === 0
        ? name
        : printed;
  const prefix = `{${f.anchor}} ${label}${brackets.length === 0 ? "" : ` [${brackets.join(", ")}]`}:`;
  const value = valueOf(f, kind);
  const expect =
    kind === "box"
      ? value === "checked"
        ? true
        : null
      : value === ""
        ? null
        : f.shown.replace(/^"(.*)"$/su, "$1");
  return {
    anchor: f.anchor,
    fullName: f.fullName,
    name,
    ...(told && l.alsoTooltip !== null ? { tooltip: l.alsoTooltip } : {}),
    page: f.page,
    prefix,
    value,
    kind,
    why,
    expect,
  };
}

const PLACE_KIND: Readonly<Record<PlaceView["kind"], (p: PlaceView) => string>> = {
  box: () => "printed box",
  boxes: (p) => `${p.boxes} printed boxes, one character each`,
  square: () => "printed square",
};

/** A place a page prints for an answer as a line of fields.md: a square's value is checked or unchecked. */
function placeEntry(p: PlaceView, page: number): FieldEntry {
  const written = p.written;
  const kind = p.kind === "square" ? "box" : "text";
  const value =
    p.kind === "square" ? (written === null ? "unchecked" : "checked") : (written?.text ?? "");
  return {
    anchor: p.anchor,
    fullName: "",
    name: p.label === "" ? `a ${PLACE_KIND[p.kind](p)}` : p.label,
    page,
    prefix: `{${p.anchor}} ${p.label} [${PLACE_KIND[p.kind](p)}]:`,
    value: oneLine(value),
    kind,
    expect: null,
    why: null,
    place: { note: written?.note ?? null, text: written?.text ?? "" },
  };
}

/** The places the projection's pages print for answers, a section a page under `title`, as fields.md lays them out. */
function placeLines(
  x: PdfProjection,
  title: string,
): { readonly lines: string[]; readonly entries: FieldEntry[] } {
  const lines: string[] = [];
  const entries: FieldEntry[] = [];
  for (const pg of x.pages.filter((p) => (p.places ?? []).length > 0)) {
    lines.push(`## page ${pg.page}${title}`);
    for (const p of pg.places ?? []) {
      const e = placeEntry(p, pg.page);
      entries.push(e);
      lines.push(lineOf(e));
    }
  }
  return { lines, entries };
}

/**
 * fields.md whole, its entries in line order, and each entry's line number. A file with no form fields lists the places
 * its pages print for answers; a form lists its fields, then the places that hold answers ao wrote into its pages.
 */
export function fieldsFile(
  name: string,
  x: PdfProjection,
): { text: string; entries: FieldEntry[] } {
  const sections = x.form?.sections ?? [];
  const places = placeLines(x, sections.length === 0 ? "" : " · answers written into the page");
  if (sections.length === 0 && places.entries.length > 0) {
    const head = `# The places ${name}'s pages print for answers, one a line: {anchor} the words that ask [kind]: value`;
    return { text: `${[head, ...places.lines].join("\n")}\n`, entries: places.entries };
  }
  const lines = [`# The form of ${name}, one field a line: {anchor} label [facts]: value`];
  const entries: FieldEntry[] = [];
  for (const s of sections) {
    lines.push(s.title === null ? `## page ${s.page}` : `## page ${s.page} · ${s.title}`);
    const bare = (e: FieldEntry): string => e.prefix.slice(e.prefix.indexOf(" "));
    const alike = s.fields.flatMap((f) => fieldEntry(f) ?? []).map(bare);
    for (const f of s.fields) {
      const once = fieldEntry(f);
      const e =
        once === null
          ? null
          : alike.filter((p) => p === bare(once)).length > 1
            ? fieldEntry(f, true)
            : once;
      if (e === null) continue;
      entries.push(e);
      lines.push(lineOf(e));
    }
  }
  lines.push(...places.lines);
  entries.push(...places.entries);
  return { text: `${lines.join("\n")}\n`, entries };
}

/** A line's value as the fill takes it, or what to write instead. */
export function wireValue(
  kind: ValueKind,
  text: string,
):
  | { readonly ok: true; readonly value: PdfFillValue }
  | { readonly ok: false; readonly instead: string } {
  if (kind === "box") {
    if (/^(checked|yes|x|on|true|ticked)$/iu.test(text)) return { ok: true, value: true };
    if (/^(unchecked|not checked|no|off|false|)$/iu.test(text)) return { ok: true, value: false };
    return { ok: false, instead: "write checked or unchecked" };
  }
  if (text === "") return { ok: true, value: null };
  if (kind === "several")
    return { ok: true, value: text.split(/\s*;\s*/u).filter((x) => x !== "") };
  return { ok: true, value: kind === "text" ? manyLines(text) : text };
}
