// README.md's Edit lines: each body file with its line count and headings, and in ao's voice its numbered items
// and how to read a body split in files, and the other files the agent may edit.
import { advice, both, fact, type GuideLine } from "@agentic-office/contracts/folder";
import { plural } from "@agentic-office/contracts/view";
import type { DocOp } from "@agentic-office/types";
import type { BodyFile } from "./split.ts";

/** README.md lists at most this many body files. */
export const README_FILES = 40;

/** What the Edit lines say, from README's facts (readme.ts). */
export interface EditFacts {
  readonly body: readonly BodyFile[];
  readonly headersProtected: boolean | null;
  readonly headerLines: number;
  readonly expressible: ReadonlySet<DocOp["op"]>;
  readonly voice: "ao" | undefined;
  /** The notes' counts when notes.md takes edits to their words (FolderSwitches.notes), else null. */
  readonly editedNotes: string | null;
}

const linesOf = (f: BodyFile): number => f.units.reduce((n, u) => n + u.lines.length, 0);

/** A file's headings of the top level, or its own top level when it has none of the document's. */
function headingsOf(f: BodyFile, top: number): string {
  let line = 1;
  const found: { readonly level: number; readonly title: string; readonly line: number }[] = [];
  for (const u of f.units) {
    if (u.heading !== null) found.push({ level: u.heading.level, title: u.heading.title, line });
    line += u.lines.length;
  }
  const level = found.some((h) => h.level === top) ? top : Math.min(...found.map((h) => h.level));
  const shown = found.filter((h) => h.level === level);
  return shown.map((h, i) => `${h.title} (${i === 0 ? "line " : ""}${h.line})`).join(" · ");
}

/** A numbered item of the first level, the parts of a document with few headings. */
const ITEM = /^\{[0-9a-z]{6}\} (?:\[[^\]]*\] )?- ⟨(\d+)\.⟩/u;

/** A file's first-level numbered items with their lines, as "items 1 (3) · 2 (18)". */
function itemsOf(f: BodyFile): string {
  const found = f.units
    .flatMap((u) => u.lines)
    .flatMap((l, i) => {
      const n = ITEM.exec(l)?.[1];
      return n === undefined ? [] : [`${n} (${i + 1})`];
    });
  return found.length === 0 ? "" : `item${found.length === 1 ? "" : "s"} ${found.join(" · ")}`;
}

function fileLine(f: BodyFile, top: number, ao: boolean): string {
  const parts = [headingsOf(f, top), ao ? itemsOf(f) : ""].filter((x) => x !== "");
  return `${f.path}, ${plural(linesOf(f), "line")}${parts.length === 0 ? "" : `: ${parts.join(" · ")}`}`;
}

/** How ao's agent reads a body split in files, which open does not print. */
const SPLIT_AO = both(
  fact("The body is too long to print here."),
  advice(
    " To change words throughout it, such as dates or a name, grep -n them over body/ and edit the lines found; to work on one part, read only its file. Read styles.md, notes.md or header-footer.md only to change them.",
  ),
);

export function editLines(facts: EditFacts): GuideLine[] {
  const levels = facts.body.flatMap((f) =>
    f.units.flatMap((u) => (u.heading === null ? [] : [u.heading.level])),
  );
  const top = Math.min(...levels);
  const ao = facts.voice === "ao";
  // The other files the agent edits, on one line.
  const others = [
    ...(facts.editedNotes === null ? [] : [`notes.md, ${facts.editedNotes}`]),
    ...(facts.headersProtected === false
      ? [
          facts.headerLines === 0
            ? "header-footer.md, empty: no section has a header or footer yet"
            : `header-footer.md, ${plural(facts.headerLines, "line")}`,
        ]
      : []),
    ...(facts.expressible.has("set_paragraph")
      ? [
          ao
            ? "styles.md, styles and file properties"
            : "styles.md, the spacing and look on a style's line, which all its paragraphs take, and the file's properties",
        ]
      : []),
  ];
  const also = others.length === 0 ? [] : [fact(`Edit also: ${others.join(" · ")}`)];
  const [only] = facts.body;
  if (facts.body.length === 1 && only !== undefined)
    return [fact(`Edit: ${fileLine(only, top, false)}`), ...also];
  const listed = facts.body.slice(0, README_FILES).map((f) => fact(fileLine(f, top, ao)));
  const more = facts.body.length - README_FILES;
  return [
    fact(`Edit: ${facts.body.length} files in body/, in order:`),
    ...listed,
    ...(more > 0 ? [fact(`and ${more} more: their headings are on their first lines`)] : []),
    ...(ao ? [SPLIT_AO] : []),
    ...also,
  ];
}
