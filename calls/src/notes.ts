// What a save says beside its changes, each a sentence on the line of the file given back that it is about. What the
// changes say themselves is left out, and so is what only a person's or an agent's own folder can hold.
import type { ReceiptNote } from "@agentic-office/contracts";
import {
  folderLookText,
  labelComputedText,
  otherNoteText,
  passageLanguageText,
  tableCountedText,
  type FolderNote,
  type LineAt,
  type SaveReport,
} from "@agentic-office/contracts/folder";
import { pointless } from "@agentic-office/service/ao";
import type { AnchorId } from "@agentic-office/types";
import type { Written } from "./edits.ts";
import type { Laid, Layout } from "./layout.ts";
import { sentence } from "./said.ts";
import type { Note } from "./types.ts";

/** What a save reports of the text edits, as far as a call speaks of it. */
export type Report = Pick<Extract<SaveReport, { outcome: "applied" }>, "changes" | "lines" | "notes" | "looks">;
/** A note, and the edit whose line it speaks of. */
export interface Told extends Note {
  readonly edit?: number;
}
export interface Noted {
  readonly report: Report;
  /** The folder's files as they were laid out, and with the edits written in them. */
  readonly base: ReadonlyMap<string, string>;
  readonly wrote: ReadonlyMap<string, string>;
  readonly before: Layout;
  readonly written: Written;
  /** The line of the file given back that a block is on, by the name the save's session has for it. */
  readonly lineNow: (anchor: AnchorId) => Laid | undefined;
}

/** At most this many of a list's new numbers are named, and the rest counted. */
const NAMED = 5;
const ANCHOR = /\{([0-9a-z]{6})\}/gu;

function numbersSaid({ items }: Extract<FolderNote, { note: "renumbered" }>): string {
  const said = items.slice(0, NAMED).map((x) => `${x.was} is now ${x.now}`);
  const more = items.length > NAMED ? `, and ${items.length - NAMED} more` : "";
  return `its number and those after it in its list changed: ${said.join(", ")}${more}`;
}

function saidOf(n: FolderNote): string | null {
  switch (n.note) {
    case "folded":
    case "marks_given":
    case "attach_restored":
    case "look_taken":
    case "caption_kept":
    case "style_line_back":
    case "own_line_kept":
    case "margin_style":
    // That a line moved is a change of its own.
    case "anchor_restored":
    case "moved_as_delete_insert":
      return null;
    // A caption's new number is a change of its line.
    case "renumbered":
      return n.captions === true ? null : numbersSaid(n);
    case "left_pointing":
      return pointless(n, "this change").seen;
    case "table_counted":
      return tableCountedText(n.words);
    case "label_computed":
      return labelComputedText(n.typed, n.now);
    case "passage_language":
      return passageLanguageText(n.language, n.document);
    case "part_left":
    case "state_look":
      return n.said;
    default:
      return otherNoteText(n.note);
  }
}

/** A new style's look and a style's own change are styles.md's to set, which no edit writes; `changes` has what followed. */
const LOOKS_UNSAID: ReadonlySet<ReceiptNote["note"]> = new Set(["tied_followed", "style_first_use", "style_changed", "spacers_removed"]);

/** What stays though its line was left out: such a note is on the line as the folder was laid out. */
const STAYED: ReadonlySet<FolderNote["note"]> = new Set(["apart_kept", "table_line_back", "last_kept"]);

const anchorIn = (files: ReadonlyMap<string, string>, at: LineAt): AnchorId | undefined =>
  /^\{([0-9a-z]{6})\}/u.exec(files.get(at.file)?.split("\n")[at.line - 1] ?? "")?.[1] as AnchorId | undefined;

export function notesOf({ report, base, wrote, before, written: asked, lineNow }: Noted): Told[] {
  /** The block a line of the files as written became: its own, or the one a new line made. */
  const written = (at: LineAt): AnchorId | undefined => {
    const made = report.lines.find((c) => c.k !== "deleted" && c.at.file === at.file && c.at.line === at.line);
    return anchorIn(wrote, at) ?? (made?.k === "inserted" ? made.anchors[0] : undefined);
  };
  const lineOf = (n: FolderNote): string | null => {
    const anchor =
      n.note === "left_pointing"
        ? n.anchor
        : n.note === "renumbered"
          ? n.items[0]?.anchor
          : STAYED.has(n.note)
            ? anchorIn(base, n.at)
            : written(n.at);
    return anchor === undefined ? null : (lineNow(anchor)?.line ?? null);
  };
  /** The edit that gives a note's line its words, or takes it out. */
  const editOf = (n: FolderNote): number | undefined => {
    if (n.note === "left_pointing" || n.note === "renumbered") return undefined;
    const anchor = STAYED.has(n.note) ? anchorIn(base, n.at) : undefined;
    const old = anchor === undefined ? undefined : before.lineOf(anchor);
    return old === undefined ? asked.editAt(n.at) : asked.named.get(old);
  };
  const by = (edit: number | undefined): { readonly edit?: number } => (edit === undefined ? {} : { edit });
  /** Its words with the names the lines have in the file given back. */
  const named = (words: string): string =>
    sentence(words.replace(ANCHOR, (whole, a: string) => `{${lineNow(a as AnchorId)?.line ?? whole.slice(1, -1)}}`));
  return [
    ...report.notes.flatMap((n): Told[] => {
      const said = saidOf(n);
      return said === null ? [] : [{ code: n.note, line: lineOf(n), said: named(said), ...by(editOf(n)) }];
    }),
    ...(report.looks ?? []).flatMap((n): Note[] => {
      if (LOOKS_UNSAID.has(n.note)) return [];
      const line = "anchor" in n ? (lineNow(n.anchor as AnchorId)?.line ?? null) : null;
      return [{ code: n.note, line, said: named(folderLookText(n).replace(/^note: /u, "")) }];
    }),
  ];
}
