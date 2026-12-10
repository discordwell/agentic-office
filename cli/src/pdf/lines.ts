// What a PDF's open prints, and the agent's lines a new layout keeps. Open prints the guide and, when they are
// short, fields.md and notes.md with their line numbers, so one read is the whole start; a long fields.md gets its
// headings. A save's layout keeps each line it did not write as the agent wrote it, and an open after a person's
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
import { workingLine } from "../working.ts";
import { folderText, laidStamps, type Layout, type PdfBase } from "./folder.ts";
import type { Sent } from "./send.ts";

/** Claude Code shows a command's output whole up to about 30,000 characters; open prints at most this many. */
const PRINTED = 28_000;

const numbered = (text: string): string =>
  text
    .replace(/\n$/u, "")
    .split("\n")
    .map((l, i) => `${String(i + 1).padStart(6)}\t${l}`)
    .join("\n");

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

const size = (lines: readonly string[]): number => lines.reduce((n, l) => n + l.length + 1, 0);

/**
 * The open's printout: the guide, then fields.md and notes.md, then each page's text, each part whole while the
 * whole stays under PRINTED; past that the pages are listed, and past that fields.md gives its headings.
 */
export function openedLines(p: Paths, layout: Layout): string[] {
  const text = (path: string): string => readFileSync(join(p.folder, path), "utf8");
  const [fields, notes] = [text("fields.md"), text("notes.md")];
  const guide = ["", text("README.md").trimEnd(), ""];
  const paths = [...layout.files.keys()].filter((path) => path.startsWith("pages/"));
  const notesPart = ["notes.md:", numbered(notes)];
  const form = ["fields.md:", numbered(fields), "", ...notesPart];
  const pagesWhole = paths.flatMap((path) => ["", `${path}:`, numbered(text(path))]);
  const listed = [
    "",
    "The pages' text, read only:",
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
  const fits = (lines: readonly string[]): boolean => size([...guide, ...lines]) <= PRINTED;
  const [body, printed] = fits([...form, ...pagesWhole])
    ? [[...form, ...pagesWhole], "fields.md, notes.md and the pages' text"]
    : fits([...form, ...listed])
      ? [[...form, ...listed], "fields.md and notes.md"]
      : [[...headings, ...listed], null];
  return [
    `${p.folder}/ holds the PDF as text. Its guide, README.md, follows${printed === null ? "" : `, then ${printed}`}.`,
    workingLine(p),
    ...guide,
    ...body,
  ];
}

/** The pages an open or a save drew, as files to read for a look. */
export const drawnLines = (paths: readonly string[]): string[] =>
  paths.length === 0
    ? []
    : [
        "",
        "Its pages as a viewer draws them now, each form field outlined with its anchor:",
        ...paths,
      ];

/** The texts of fields.md and notes.md a save's layout writes in place of its own: the lines the save did not write. */
export function keptLines(x: {
  readonly fieldsNow: string;
  readonly notesNow: string;
  readonly layout: Layout;
  readonly problems: readonly Problem[];
  readonly fills: Sent<Fill>;
  readonly notes: Sent<NoteChange>;
  readonly stamps: Sent<NoteChange>;
}): Map<string, string> {
  const lineNumbers = (file: Problem["file"]): Set<number> =>
    new Set([
      ...x.problems.flatMap((q) => (q.file === file && q.line !== null ? [q.line] : [])),
      ...(file === "fields.md" ? x.fills.refused.map((r) => r.item.line) : []),
      ...[...x.notes.refused, ...x.stamps.refused].flatMap((r) =>
        r.item.file !== file || r.item.line === null ? [] : [r.item.line],
      ),
    ]);
  const out = new Map<string, string>();
  for (const [file, now] of [
    ["fields.md", x.fieldsNow],
    ["notes.md", x.notesNow],
  ] as const) {
    const keep = lineNumbers(file);
    const fresh = x.layout.files.get(file)?.text ?? "";
    if (keep.size === 0) continue;
    out.set(
      file,
      withLines(
        fresh,
        now.split("\n").filter((_, i) => keep.has(i + 1)),
      ),
    );
  }
  return out;
}

/** `kept` laid onto a fresh text: a kept line with an anchor in place of the fresh one, any other at the end. */
function withLines(fresh: string, kept: readonly string[]): string {
  const anchorOf = (l: string): string | null => /^\{([^}\s]*)\}/u.exec(l)?.[1] ?? null;
  const byAnchor = new Map(
    kept.flatMap((l) => (anchorOf(l) === null ? [] : [[anchorOf(l), l] as const])),
  );
  const lines = fresh.replace(/\n$/u, "").split("\n");
  const placed = lines.map((l) => byAnchor.get(anchorOf(l)) ?? l);
  const rest = kept.filter((l) => {
    const a = anchorOf(l);
    return a === null || !lines.some((f) => anchorOf(f) === a);
  });
  return `${[...placed, ...rest].join("\n")}\n`;
}

/**
 * The agent's unsaved edits on a new layout of a file a person changed: a field edit moves to the field of the same
 * full name when the person left its value as the old layout had it, and a new note line comes along; every other
 * edit is named as not kept.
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
  if (lines.length > 0)
    keep.set("fields.md", withLines(layout.files.get("fields.md")?.text ?? "", lines));
  if (notes.length > 0)
    keep.set("notes.md", withLines(layout.files.get("notes.md")?.text ?? "", notes));
  return {
    keep,
    lost:
      lost.length === 0
        ? []
        : ["These edits of yours overlap the file's own changes and were not kept:", ...lost],
  };
}
