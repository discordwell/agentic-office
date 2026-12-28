// What an arm sets for the folder. The host builds it, never from the model, and the renderer, the save, the guide
// and doc_save's text all read this one value.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { ClosingMode } from "../built.ts";
import type { GuideForm } from "./guide.ts";
import type { FolderShape } from "./types.ts";

export interface FolderSwitches {
  readonly shape: FolderShape;
  /** A body file's cap in characters: ao's host sets 12,000. */
  readonly fileChars: number;
  /** What a save may write: LINE_OPS (line-ops.ts), and what the host adds to them. */
  readonly expressible: ReadonlySet<DocOp["op"]>;
  /** The host draws pages (its sessions have a converter), so the folder holds pages.md. */
  readonly pages?: boolean;
  /** How a save closes the turn, the session's DocPolicy.closing (built.ts). Absent: "stated". */
  readonly closing?: ClosingMode;
  /** "ao": README.md speaks of `ao save` and of no claim or turn. */
  readonly voice?: "ao";
  /**
   * "typed": a changed line's new words carry the marks the line gives them (replace_text's marks). Absent: they take
   * the marks of the words they replace, and a note says which.
   */
  readonly newWordMarks?: "typed";
  /** "edit": notes.md takes changes to a note's words, as body lines take theirs. Absent: read only. */
  readonly notes?: "edit";
  /**
   * What turned tracking on, which README.md names: "file", the file's own Track Changes setting; "asked", the
   * caller's --track. Absent: the session's mode alone.
   */
  readonly trackedBy?: "file" | "asked";
  /**
   * The host turns a body line's citation markers into footnotes at a save, so README.md says how one is written.
   * Absent: a marker is the line's own text.
   */
  readonly cites?: true;
  /**
   * A save writes what its lines ask and no more: a caption's and a table's rows' keeps (diff/captions.ts,
   * diff/table-keep.ts) and the colour of a cell whose state changes (diff/states.ts) stay as the file has them.
   * Absent: a save sets those by its own rules.
   */
  readonly onlyAsked?: true;
  /**
   * The folder is read by a program that names every line: a header or footer that takes no edit, as a letterhead, has
   * its lines with their names all the same.
   */
  readonly everyLine?: true;
  /**
   * A line reads the same whoever edits, since a program gives one reading to all and takes any line of it back. Absent:
   * the pending look of a paragraph's mark, as of an item's number, is words of the line for its own author alone.
   */
  readonly sameForAll?: true;
  /**
   * The lines that whoever wrote the folder moved, where that is known: of a line and those it went past, it is the one
   * that moves. Absent, or none: the fewest lines that explain the new order.
   */
  readonly went?: ReadonlySet<AnchorId>;
  /** The form README.md is asked for in (guide.ts). Absent: all its lines. */
  readonly guide?: GuideForm;
  /** False: the folder has no README.md, as no one reads its guide where a program holds the folder (calls). */
  readonly readme?: false;
}
