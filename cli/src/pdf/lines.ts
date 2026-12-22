// What a PDF's open prints, and the agent's lines a new layout keeps. Open prints the guide and, when they are
// short, fields.md, notes.md and page-order.md with their line numbers, so one read is the whole start; a long
// fields.md gets its headings, a long page-order.md its count. A save's layout keeps each line it did not write as the agent wrote it, and an open after a person's
// change carries each field edit over by the field's full name where the person left that field.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  fieldsDiff,
  lineOf as fieldLine,
  notesDiff,
  type Fill,
  type NoteChange,
  type Problem,
} from "@agentic-office/service/ao/pdf";
import type { Paths } from "@agentic-office/host/state";
import { numbered, openedSaid, size, within, type Shown } from "../open-print.ts";
import type { Said } from "../verbs.ts";
import { workingLine } from "../working.ts";
import { editedPages, folderText, laidStamps, type Layout, type PdfBase } from "./folder.ts";
import { pdfSums } from "./left-untrue.ts";
import type { Sent } from "./send.ts";

/** page-order.md is printed whole up to this many characters, a page a line. */
const ORDER = 9_000;

const firstWords = (text: string): string => {
  const words = text
    .split("\n")
    .slice(1)
    .join(" ")
    .split(/\s+/u)
    .filter((w) => w !== "" && w !== "#");
  return words.length === 0
    ? "(no text)"
    : `${words.slice(0, 10).join(" ")}${words.length > 10 ? " …" : ""}`;
};

/**
 * fields.md and notes.md, then each page's text, each part whole while all fit in `room`; past that the pages are
 * listed, and past that fields.md gives its headings.
 */
function shownIn(p: Paths, layout: Layout, room: number): Shown {
  const text = (path: string): string => readFileSync(join(p.folder, path), "utf8");
  const [fields, notes, order] = [text("fields.md"), text("notes.md"), text("page-order.md")];
  const paths = [...layout.files.keys()].filter((path) => path.startsWith("pages/"));
  const orderPart =
    order.length <= ORDER
      ? ["", "page-order.md:", ...numbered(order)]
      : ["", `page-order.md has a line for each of its ${paths.length} pages, too many to print here.`];
  const notesPart = ["notes.md:", ...numbered(notes), ...orderPart];
  const form = ["fields.md:", ...numbered(fields), "", ...notesPart];
  const pagesWhole = paths.flatMap((path) => ["", `${path}:`, ...numbered(text(path))]);
  const listed = [
    "",
    `The pages' text${paths.some((path) => layout.files.get(path)?.editable === true) ? "" : ", read only"}:`,
    ...paths.map((path) => `  ${path}: ${firstWords(text(path))}`),
  ];
  const headings = [
    `fields.md has ${fields.split("\n").length - 1} lines, too many to print here: read the part you need. Its headings:`,
    ...fields
      .split("\n")
      .flatMap((l, i) => (l.startsWith("## ") ? [`  line ${i + 1}: ${l.slice(3)}`] : [])),
    "",
    ...notesPart,
  ];
  if (size([...form, ...pagesWhole]) <= room)
    return {
      then: ", then fields.md, notes.md, page-order.md and the pages' text",
      lines: [...form, ...pagesWhole],
    };
  if (size([...form, ...listed]) <= room)
    return { then: ", then fields.md, notes.md and page-order.md", lines: [...form, ...listed] };
  const files = ["fields.md", "notes.md", "page-order.md", ...paths];
  return { then: "", lines: within([...headings, ...listed], room, p.folder, files) };
}

/** `drawn`: the lines that name the pages an open drew. */
export const pdfOpened = (
  p: Paths,
  layout: Layout,
  drawn: readonly string[],
  ...first: readonly string[]
): Said =>
  openedSaid({
    kind: "pdf",
    name: p.name,
    folder: p.folder,
    first,
    holds: `${p.folder}/ holds the PDF as text.`,
    working: workingLine(p),
    guide: readFileSync(join(p.folder, "README.md"), "utf8").trimEnd(),
    text: (room) => shownIn(p, layout, room),
    last: [...pdfSums(layout.base), ...drawn],
  });

/** The pages an open or a save drew, as files to read for a look. */
export const drawnLines = (paths: readonly string[]): string[] =>
  paths.length === 0
    ? []
    : [
        "",
        "Its pages as a viewer draws them now, each form field outlined with its anchor:",
        ...paths,
      ];

/** The folder a save leaves: the layout's text with each line the save did not write kept as the agent wrote it. */
export interface Kept {
  /** The texts of fields.md and notes.md the layout writes in place of its own. */
  readonly texts: Map<string, string>;
  /** Where the agent's line numbered `line` stands as the save leaves its file, with its words; null for a line it wrote. */
  readonly laid: (
    file: Problem["file"],
    line: number,
  ) => { readonly line: number; readonly text: string } | null;
  /** The line of a file as the save leaves it that starts with `{anchor}`. */
  readonly lineOf: (file: Problem["file"], anchor: string) => number | null;
}

export function keptLines(x: {
  readonly fieldsNow: string;
  readonly notesNow: string;
  readonly layout: Layout;
  readonly problems: readonly Problem[];
  readonly fills: Sent<Fill>;
  readonly notes: Sent<NoteChange>;
  readonly stamps: Sent<NoteChange>;
}): Kept {
  const lineNumbers = (file: Problem["file"]): Set<number> =>
    new Set([
      ...x.problems.flatMap((q) => (q.file === file && q.line !== null ? [q.line] : [])),
      ...(file === "fields.md" ? x.fills.refused.map((r) => r.item.line) : []),
      ...[...x.notes.refused, ...x.stamps.refused].flatMap((r) =>
        r.item.file !== file || r.item.line === null ? [] : [r.item.line],
      ),
    ]);
  const texts = new Map<string, string>();
  const final = new Map<string, string[]>();
  const moved = new Map<string, Map<number, number>>();
  for (const [file, now] of [
    ["fields.md", x.fieldsNow],
    ["notes.md", x.notesNow],
  ] as const) {
    const keep = lineNumbers(file);
    const fresh = x.layout.files.get(file)?.text ?? "";
    const agents = now.split("\n");
    const numbers = agents.flatMap((_, i) => (keep.has(i + 1) ? [i + 1] : []));
    const laid = withLines(
      fresh,
      numbers.map((n) => agents[n - 1] ?? ""),
    );
    final.set(file, laid.text.split("\n"));
    moved.set(file, new Map(numbers.map((n, i) => [n, laid.at[i] ?? n])));
    if (keep.size > 0) texts.set(file, laid.text);
  }
  return {
    texts,
    laid: (file, line) => {
      const at = moved.get(file)?.get(line);
      return at === undefined ? null : { line: at, text: final.get(file)?.[at - 1] ?? "" };
    },
    lineOf: (file, anchor) => {
      const k = (final.get(file) ?? []).findIndex((l) => l.startsWith(`{${anchor}}`));
      return k < 0 ? null : k + 1;
    },
  };
}

/**
 * `kept` laid onto a fresh text: a kept line with an anchor in place of the fresh one, any other at the end; `at` is
 * each kept line's number in the text.
 */
function withLines(
  fresh: string,
  kept: readonly string[],
): { readonly text: string; readonly at: readonly number[] } {
  const anchorOf = (l: string): string | null => /^\{([^}\s]*)\}/u.exec(l)?.[1] ?? null;
  const lines = fresh.replace(/\n$/u, "").split("\n");
  const out = [...lines];
  const at = kept.map((l) => {
    const a = anchorOf(l);
    const k = a === null ? -1 : lines.findIndex((f) => anchorOf(f) === a);
    if (k < 0) return out.push(l);
    out[k] = l;
    return k + 1;
  });
  return { text: `${out.join("\n")}\n`, at };
}

/**
 * The agent's unsaved edits on a new layout of a file a person changed: a field edit moves to the field of the same
 * full name when the person left its value as the old layout had it, a new note line comes along, and so does a page's
 * file where the page prints what it did; every other edit is named as not kept.
 */
export function carriedOver(
  p: Paths,
  base: PdfBase,
  layout: Layout,
): { readonly keep: Map<string, string>; readonly lost: string[] } {
  const fd = fieldsDiff(folderText(p, base, "fields.md"), base.fields);
  const nd = notesDiff(folderText(p, base, "notes.md"), base.notes, laidStamps(base));
  const byName = new Map(layout.base.fields.map((e) => [e.fullName, e] as const));
  const lost: string[] = [];
  const lines: string[] = [];
  for (const f of fd.fills) {
    const now = byName.get(f.entry.fullName);
    if (now !== undefined && now.value === f.entry.value && now.why === null)
      lines.push(fieldLine({ prefix: now.prefix, value: f.text }));
    else
      lost.push(
        `- fields.md line ${f.line} ${f.entry.name}: you wrote "${f.text}", the file now has "${now?.value ?? "no such field"}"`,
      );
  }
  // A printed place's line moves to its place by anchor when the person left the place's value as it was.
  for (const c of fd.places) {
    const was = base.fields.find((e) => e.anchor === c.place);
    const now = layout.base.fields.find((e) => e.anchor === c.place);
    if (now !== undefined && now.value === was?.value && c.text !== null) lines.push(c.text);
    else
      lost.push(
        `- fields.md line ${c.line ?? "?"} ${c.name}: the file now has "${now?.value ?? "no such place"}"`,
      );
  }
  const changed = [...nd.notes, ...nd.stamps];
  const notes = changed.flatMap((n) => (n.text === null ? [] : [n.text]));
  for (const n of changed.filter((x) => x.text === null))
    lost.push(
      `- notes.md ${n.line === null ? "" : `line ${n.line} `}${n.name}: the file's notes changed, so this change of a note was not kept`,
    );
  const keep = new Map<string, string>();
  for (const path of editedPages(p, base)) {
    if (layout.files.get(path)?.text === base.files[path]) keep.set(path, folderText(p, base, path));
    else {
      const was = new Set((base.files[path] ?? "").split("\n"));
      const mine = folderText(p, base, path).split("\n");
      lost.push(...mine.flatMap((l, k) => (was.has(l) ? [] : [`- ${path} line ${k + 1}: you wrote "${l}", and the page changed`])));
    }
  }
  if (lines.length > 0)
    keep.set("fields.md", withLines(layout.files.get("fields.md")?.text ?? "", lines).text);
  if (notes.length > 0)
    keep.set("notes.md", withLines(layout.files.get("notes.md")?.text ?? "", notes).text);
  return {
    keep,
    lost:
      lost.length === 0
        ? []
        : ["These edits of yours overlap the file's own changes and were not kept:", ...lost],
  };
}
