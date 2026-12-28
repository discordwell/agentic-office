// A PDF as its lines: what its pages print, its fields, its marks, its running lines and the pages themselves, each with
// its data. A line's name is made of what it stands for: a field's and a mark's object in the file, a printed line's
// place on its page. So one page read by itself has the names the whole file has.
import type { FieldModel, NoteModel, PdfViewSwitches } from "@agentic-office/contracts";
import { FB_VIEW, fileLine } from "@agentic-office/contracts/pdf-view";
import { fieldEntry, noteWhere, stampEntries } from "@agentic-office/service/ao/pdf";
import { readText } from "@agentic-office/service/ao/word-from-pdf";
import { unfillable } from "@agentic-office/service/core/pdf/fill";
import { dictOf } from "@agentic-office/service/core/pdf/objects";
import { fieldLine, formatted, formatText, isBox, noteLineOf, pageView, shownValue } from "@agentic-office/service/core/pdf/projection";
import { displaySize, pageTree, quadsOf, sizeName, type PageModel, type PageNode } from "@agentic-office/service/core/pdf/read";
import type { AnchorId, ObjRef, PageKey, Rect } from "@agentic-office/types";
import type { Box } from "../types.ts";
import { colourOf, stampKind } from "./look.ts";
import type { Read } from "./open.ts";
import { FIXED } from "./said.ts";
import type { PdfField, PdfLine, PdfMark, PdfMarkKind, PdfPage, PdfRunning, PdfWords } from "./types.ts";

/** A page as it prints its lines, those beside the fields of its form among them. */
export const PLAIN: PdfViewSwitches = { ...FB_VIEW, view: "plain" };

const hundredth = (n: number): number => Math.round(n * 100) / 100;
export const boxOf = (r: Rect): Box => [r.x0, r.top, r.x1 - r.x0, r.bottom - r.top].map(hundredth) as unknown as Box;

const nameOf = (kind: string, ref: ObjRef): string => `${kind}${ref.replace(/ 0$/u, "").replace(" ", "g")}`;
export const fieldName = (f: Pick<FieldModel, "ref">): string => nameOf("f", f.ref);
export const markName = (ref: ObjRef): string => nameOf("m", ref);
export const pageName = (page: number): string => `p${page}`;

/** Names of places, the second of two at one place told apart. */
function placeNames(page: number): (r: Rect) => string {
  const given = new Map<string, number>();
  return (r) => {
    const name = `${pageName(page)}x${Math.round(r.x0)}y${Math.round(r.top)}`.replaceAll("-", "n");
    const nth = (given.get(name) ?? 0) + 1;
    given.set(name, nth);
    return nth === 1 ? name : `${name}n${nth}`;
  };
}

/** Letters that the file gives no meaning, as a typeface without its list of letters does, are each told as one unknown. */
const readable = (text: string): string => text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ue000-\uf8ff]/gu, "\ufffd");

/** What a page prints, each line with the block of the page that it is. */
export function printedOn({ model }: Read, index: number): { readonly line: PdfWords; readonly block: AnchorId }[] {
  const page = model.pages[index];
  if (page === undefined) return [];
  const named = placeNames(index + 1);
  const views = new Map(pageView(model, index, PLAIN, true).blocks.map((b) => [b.anchor, b]));
  return page.blocks.flatMap((b) => {
    const view = views.get(b.anchor);
    const lines = b.lines.flatMap((i) => page.lines[i] ?? []);
    const boxes = lines.map((l) => boxOf(l.rect));
    if (view === undefined || view.text.trim() === "") return [];
    const read = lines.map(readText);
    const turned = lines.some((l, i) => l.text !== read[i]);
    const text = readable(fileLine(turned ? { ...view, text: read.join(" "), covered: [] } : view));
    const line: PdfWords = { line: named(b.rect), part: "words", text, page: index + 1, field: null, box: boxOf(b.rect), boxes };
    return [{ line, block: b.anchor }];
  });
}

const FIELD_KINDS = {
  text: "text",
  checkbox: "radio",
  radio: "radio",
  combo: "dropdown",
  list: "list",
  signature: "signature",
  push_button: "button",
} as const;

/** What a field holds, as `change` takes it. */
function valueOf({ model }: Read, f: FieldModel): PdfField["value"] {
  const v = f.value;
  if (isBox(f)) return v.v === "state" && v.on;
  switch (v.v) {
    case "empty":
      return null;
    case "text":
      return v.text === "" ? null : v.text;
    case "state":
      return v.on ? bare(v.state) : null;
    case "chosen":
      return f.flags.multiSelect ? v.exports : (v.exports[0] ?? null);
    case "signed":
      return model.signatures.find((s) => s.key === v.by)?.signer ?? "";
  }
}

/** A button's state without the slash the model names it with. */
const bare = (state: string): string => state.replace(/^\//u, "");

/** Why no field of the file is written, whatever the field. */
export function unwritten({ model, unlocked }: Read): string | null {
  if (unlocked) return "the file is locked with a cipher that is read here and not written";
  if (model.writable.ok) return null;
  return {
    portfolio: "the file is a portfolio, a cover with other files in it",
    xfa_dynamic: "the form is of a kind that a program draws, and has no pages of its own",
    repaired_signed: "the file is signed and damaged, so that nothing can be added after what is signed",
  }[model.writable.why];
}

function fixedOf(read: Read, f: FieldModel, why: string | null): string | null {
  if (f.kind === "push_button") return "it is a button, which holds no value";
  const all = unwritten(read);
  if (all !== null) return all;
  if (why !== null) return why;
  const no = unfillable(f, null);
  if (no?.code === "read_only_field") return FIXED[no.why];
  if (no?.code === "unsupported_in_v1") return FIXED.rich_text;
  if (!f.readersAgree) return FIXED.two_ways;
  return read.model.rights.byFamily.fill.ok ? null : "a signature or the lock of the file lets nobody fill it in";
}

/** A field's label, in the folder's words or by its tooltip; null where the file gives it no words but its name. */
const labelOf = (f: FieldModel): string | null => (f.label.source === "name" ? (f.tooltip ?? null) : (f.label.text ?? f.tooltip));

/** What a viewer shows in the field; "" for nothing. */
function shownOf({ model }: Read, f: FieldModel, value: string): string {
  if (isBox(f)) return f.value.v === "state" && f.value.on ? "checked" : "";
  if (f.kind === "text" && f.value.v === "text") return formatted(f.value.text, f.format).replace(/\r\n?/gu, "\n");
  return f.value.v === "signed" ? shownValue(f, model, FB_VIEW) : value;
}

function fieldOf(read: Read, f: FieldModel, byAnchor: ReadonlyMap<FieldModel["anchor"], FieldModel>, pageOf: ReadonlyMap<PageKey, number>): PdfField {
  const line = fieldLine(f, read.model, byAnchor, FB_VIEW);
  const entry = fieldEntry(line);
  const box = isBox(f);
  const places = f.widgets.flatMap((w) => {
    const page = pageOf.get(w.page);
    if (page === undefined || w.visible !== "yes") return [];
    const choice = box || w.onState === null ? {} : { choice: bare(w.onState) };
    return [{ page, box: boxOf(w.rect), ...choice }];
  });
  const text = entry === null ? `${line.label.text ?? f.fullName} [button]:` : `${entry.prefix.slice(entry.prefix.indexOf("} ") + 2)}${entry.value === "" ? "" : ` ${entry.value}`}`;
  const choices = box ? [] : f.choices.map((c) => ({ value: bare(c.export), shown: c.shown.trim() === "" ? bare(c.export) : c.shown }));
  const value = valueOf(read, f);
  return {
    line: fieldName(f),
    part: "fields",
    text,
    page: places[0]?.page ?? line.page,
    field: f.fullName,
    box: places[0]?.box ?? null,
    kind: box ? "checkbox" : FIELD_KINDS[f.kind],
    label: labelOf(f),
    value,
    shown: shownOf(read, f, entry?.value ?? ""),
    choices,
    places,
    required: f.flags.required,
    fixed: fixedOf(read, f, entry?.why ?? null),
    most: f.maxLen,
    multiline: f.flags.multiline,
    typed: f.kind === "combo" && f.flags.editable,
    several: f.kind === "list" && f.flags.multiSelect,
    format: f.format === null ? null : formatText(f.format),
  };
}

export const MARK_KINDS: Readonly<Record<NoteModel["kind"], PdfMarkKind>> = {
  note: "note",
  free_text: "words",
  highlight: "highlight",
  underline: "underline",
  strikeout: "strikeout",
  squiggly: "squiggly",
  ink: "drawing",
  shape: "shape",
  stamp: "stamp",
  file: "file",
  link: "other",
  redact: "redaction",
  caret: "caret",
  other: "other",
};
/** A mark's kind as its line says it. */
const SAID: Readonly<Record<PdfMarkKind, string>> = {
  note: "note",
  words: "words on the page",
  tick: "tick",
  picture: "picture",
  highlight: "highlight",
  underline: "underline",
  strikeout: "strikeout",
  squiggly: "squiggly line",
  stamp: "stamp",
  drawing: "drawing",
  shape: "shape",
  caret: "caret",
  file: "attached file",
  redaction: "box to black out",
  other: "mark",
};
/** What a day or a moment is written as; a file may have any words there. */
const ISO = /^\d{4}-\d{2}-\d{2}(?:T|$)/u;
/** What lies over whatever the page has there, and is not about it. */
const LIES_OVER: ReadonlySet<PdfMarkKind> = new Set(["words", "tick", "picture", "stamp", "drawing", "shape", "redaction"]);
const ON_WORDS: ReadonlySet<PdfMarkKind> = new Set(["highlight", "underline", "strikeout", "squiggly"]);

function marksOf(read: Read, nodes: readonly PageNode[], pageOf: ReadonlyMap<PageKey, number>): PdfMark[] {
  const { doc, model } = read;
  const all = model.notes.map((n) => noteLineOf(model, n, FB_VIEW));
  const byAnchor = new Map(model.notes.map((n) => [n.anchor, markName(n.ref)] as const));
  // A folder's line names another by its anchor there; here a mark and a field have other names.
  const names = new Map([...byAnchor, ...(model.form?.fields ?? []).map((f) => [f.anchor, fieldName(f)] as const)]);
  const renamed = (text: string): string => text.replace(/\{([0-9a-z]{6})\}/gu, (was, a: string) => (names.has(a as NoteModel["anchor"]) ? `{${names.get(a as NoteModel["anchor"])}}` : was));
  return model.notes.flatMap((n, i): PdfMark[] => {
    const [line, page] = [all[i], pageOf.get(n.page) ?? 0];
    const node = nodes[page - 1];
    if (line === undefined || node === undefined) return [];
    const words = n.text ?? "";
    const kind = MARK_KINDS[n.kind] === "stamp" ? stampKind(doc, n.ref) : MARK_KINDS[n.kind];
    const by = n.author === null ? "" : `, by ${n.author}`;
    const day = n.modified === null ? "" : `, ${n.modified.slice(0, 10)}`;
    return [
      {
        line: markName(n.ref),
        part: "marks",
        text: `page ${page}, ${SAID[kind]}${LIES_OVER.has(kind) ? "" : renamed(noteWhere({ ...line, place: null }, all))}${by}${day}: ${words.replace(/\r\n?|\n/gu, " ")}`.trimEnd(),
        page,
        field: null,
        box: boxOf(n.rect),
        kind,
        id: n.nm,
        boxes: ON_WORDS.has(kind) ? quadsOf(doc, { t: "ref", v: n.ref }, node).map(boxOf) : [],
        author: n.author,
        date: n.modified !== null && ISO.test(n.modified) ? n.modified : null,
        words,
        on: n.on?.quoted ?? null,
        colour: colourOf(doc, n.ref),
        answers: n.replyTo === null ? null : (byAnchor.get(n.replyTo) ?? null),
        hidden: n.hidden,
      },
    ];
  });
}

function runningOf({ model }: Read): PdfRunning[] {
  const pages = model.pages.map((p, i) => ({ page: i + 1, stamps: p.stamps.map((s) => ({ ...s, running: true })) }));
  return stampEntries({ pages, facts: { pageCount: pages.length } }).flatMap((s, i): PdfRunning[] => {
    const first = model.pages[(s.pages[0] ?? 0) - 1]?.stamps.find((x) => x.at === s.at && x.text === s.text && x.size === s.size);
    if (first === undefined) return [];
    const { text: words, pages: on, at, numbered, size } = s;
    return [{ line: `r${i + 1}`, part: "running", text: s.line, page: on[0] ?? 1, field: null, box: boxOf(first.rect), words, pages: on, at, numbered, size }];
  });
}

/** What stands on a page, in the words of its own line. */
const HOLDS = {
  scanned: "a scan, with no words to read",
  recognised: "a scan, its words read by a machine",
  drawing: "no words, a picture or a drawing",
  nothing: "nothing on it",
} as const;
const FIRST = 7;

function pageLine(p: PageModel, node: PageNode, page: number, printed: readonly PdfWords[], read: boolean): PdfPage {
  const { w, h } = displaySize(node);
  const holds = !read ? null : p.blank ? "nothing" : ({ real: "words", mixed: "words", scanned: "scanned", ocr_layer: "recognised", none: "drawing" } as const)[p.text];
  const words = printed.flatMap((l) => l.text.replace(/^# /u, "").split(/\s+/u)).filter((x) => x !== "" && x !== "·" && x !== "|");
  const count = `${words.length} word${words.length === 1 ? "" : "s"}: "${words.slice(0, FIRST).join(" ")}${words.length > FIRST ? "…" : ""}"`;
  const counted = (n: number, one: string): string[] => (n === 0 ? [] : [`${n} ${one}${n === 1 ? "" : "s"}`]);
  const beside = [...counted(p.widgets.length, "field"), ...counted(p.notes.length, "mark")];
  const said = [...(holds === null || holds === "words" ? [] : [HOLDS[holds]]), ...beside, ...(words.length === 0 ? [] : [count])].join(", ");
  return {
    line: pageName(page),
    part: "pages",
    text: `page ${page} · ${sizeName({ ...node, userUnit: 1 })}${said === "" ? "" : ` · ${said}`}`,
    page,
    field: null,
    box: null,
    label: p.label === String(page) ? null : p.label,
    width: hundredth(w),
    height: hundredth(h),
    turn: p.rotate,
    holds,
  };
}

/** Every line that is read of a file: what each page prints, then the fields, the marks, the running lines and the pages. */
export function linesOf(read: Read): PdfLine[] {
  const { model, engine } = read;
  const nodes = pageTree(read.doc);
  const pageOf = new Map(model.pages.map((p, i) => [p.key, i + 1] as const));
  const fields = model.form?.fields ?? [];
  const byAnchor = new Map(fields.map((f) => [f.anchor, f] as const));
  const printed = model.pages.map((_, i) => printedOn(read, i).map((p) => p.line));
  return [
    ...printed.flat(),
    ...fields.map((f) => fieldOf(read, f, byAnchor, pageOf)),
    ...marksOf(read, nodes, pageOf),
    ...runningOf(read),
    ...model.pages.flatMap((p, i) => (nodes[i] === undefined ? [] : [pageLine(p, nodes[i], i + 1, printed[i] ?? [], engine.only?.has(i) ?? true)])),
  ];
}

/** What somebody said in a line: a field's value and not its choices, a mark's words and its author. */
export function saidBy(l: PdfLine): string {
  if (l.part === "fields") return [...new Set([l.value ?? "", l.shown].flat().map(String))].join("\n");
  if (l.part === "marks") return `${l.words}\n${l.author ?? ""}`;
  return l.part === "pages" ? "" : l.text;
}
