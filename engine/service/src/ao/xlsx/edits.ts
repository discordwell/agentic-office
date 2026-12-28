// What a save writes, in the folder's terms: each edit names the file and lines it came from and holds what the
// workbook tools take, every address as the folder laid it out. send.ts turns them into calls.
import type {
  ChartItem,
  FormatTargetInput,
  FreezeInput,
  PrintInput,
  TabItem,
} from "@agentic-office/contracts";
import type { Area, CellsTake, ChartLookIn, Expect, NewRule, SortRows, TakesSaid, ValueInput } from "@agentic-office/types";
import type { Axis, Span } from "./line-spans.ts";
import type { SortAsked } from "./parse.ts";
import { typed } from "./text.ts";

export interface From {
  readonly file: string;
  /** The lines of the file it came from, from 1. */
  readonly lines: readonly number[];
  /** What the line held at the layout, and what it holds now, as the receipt names a change. */
  readonly before: string;
  readonly after: string;
  /** No line of the file holds it now: `lines` are the layout's, which name other lines of the file. */
  readonly gone?: true;
}

/**
 * A cell of the lines an insert adds, which the insert's own lines name: `at` names it by its new number or letter, as
 * the folder's numbers run with those lines put in after line `after`, and a save writes it once the insert has made it.
 */
export interface Under {
  readonly axis: "rows" | "cols";
  readonly after: number;
  /** One cell of a range line over old rows and new, which the receipt names as a whole. */
  readonly ranged?: true;
  /** Of a new column's cell on a row the save inserts too: the row that insert goes after. */
  readonly row?: number;
}

/** A cell of a `+ |` line: what it is read as, and its text. */
export interface TypedCell {
  readonly value: ValueInput;
  readonly text: string;
}

/** A run of `+ |` lines as the file holds it, whose rows its formulas count. */
export interface PlusRun {
  /** Its lines, one that no save writes among them. */
  readonly count: number;
  /** The lines that add its rows, as written. */
  readonly text: string;
  /** The place in the run, from 0, of each line that adds a row; without it every line does. */
  readonly rows?: readonly number[];
}

export type SheetEdit =
  | {
      readonly kind: "set";
      readonly sheet: string;
      readonly at: string;
      readonly value: ValueInput;
      readonly expect: Expect | null;
      readonly departure: boolean;
      readonly from: From;
      readonly under?: Under;
      /** The value is a formula in the numbers the save leaves, which no formula laid out says: a total that now
       * ends on a new row. It goes in as written once the save's inserts are made. */
      readonly left?: true;
      /** A cell of a range line, `line`, down a new column with rows inserted among its own: the line's first cell and
       * its formula there, which goes down from that cell as a fill does. */
      readonly down?: { readonly line: string; readonly at: string; readonly formula: string };
      /** A `+ |` line's cell: the rows its run adds, which no insert line names, and the run's lines as written. */
      readonly plus?: PlusRun;
      /** A `+ |` line's cell that goes once its row is in, as the insert was refused for one of its run's: the insert. */
      readonly of?: SheetEdit;
      /** Its cell is inside a merge, which the save undoes (split-merges.ts). */
      readonly split?: true;
      /** Its row is one of the list right above, as whoever asks says, whatever the list's columns hold. */
      readonly ofList?: true;
    }
  | {
      readonly kind: "fill";
      readonly sheet: string;
      readonly range: string;
      readonly formula: string;
      readonly expect: string | null;
      readonly from: From;
      /** As a set's. */
      readonly split?: true;
    }
  | {
      readonly kind: "note";
      readonly sheet: string;
      readonly at: string;
      readonly text: string | null;
      readonly expect: string | null;
      /** The name a new note's line gives; without it the save's author signs. */
      readonly author?: string;
      /** It is the cell's link, and its text where the link goes. */
      readonly link?: true;
      /** As a set_notes item's: who writes the words and when, and whether they answer what stands there. */
      readonly by?: { readonly author: string; readonly date: string };
      readonly answer?: true;
      readonly from: From;
      readonly under?: Under;
    }
  | {
      readonly kind: "insert";
      readonly sheet: string;
      readonly axis: "rows" | "cols";
      readonly after: number;
      readonly count: number;
      readonly values: readonly Readonly<Record<string, ValueInput>>[] | null;
      readonly header: string | null;
      readonly formula: string | null;
      readonly numberFormat: string | null;
      /** A `+ |` run's `values` as its lines type them, their formulas in the folder's numbers. */
      readonly typed?: readonly Readonly<Record<string, TypedCell>>[];
      /** Of a `+ |` run: the run as the file holds it. */
      readonly plus?: PlusRun;
      /** Its rows are put into the list they land in, by name (InsertLines.ofList). */
      readonly ofList?: true;
      readonly from: From;
    }
  | {
      readonly kind: "delete";
      readonly sheet: string;
      readonly axis: "rows" | "cols";
      readonly first: number;
      readonly last: number;
      /** What reads them is left with #REF!, as Excel leaves it. */
      readonly breaks?: true;
      readonly from: From;
    }
  /** A sheet added, renamed, moved, hidden, shown or deleted: one op of sheet.tabs; `like`: one added as a copy. */
  | {
      readonly kind: "tab";
      readonly item: TabItem;
      /** Of a sheet taken out: as a delete's. */
      readonly breaks?: true;
      readonly like?: { readonly of: string; readonly empty: boolean };
      readonly from: From;
    }
  /** A sheet's frozen panes and printing. */
  | {
      readonly kind: "view";
      readonly sheet: string;
      readonly freeze: FreezeInput | null;
      readonly print: PrintInput | null;
      readonly from: From;
      /** Its lines are named as the save's inserts leave the sheet: it goes once they are made (late-views.ts). */
      readonly late?: true;
    }
  /** Whole rows given a height, or whole rows or columns hidden or shown again: a format op's lines. */
  | {
      readonly kind: "lines";
      readonly sheet: string;
      readonly axis: Axis;
      readonly spans: readonly Span[];
      readonly set: { readonly height: number | "fit" } | { readonly hidden: boolean };
      readonly from: From;
    }
  /** One look of format.md: a sheet.format target. */
  | {
      readonly kind: "look";
      readonly sheet: string;
      readonly target: FormatTargetInput;
      readonly from: From;
      /** Its range names lines as the save's inserts leave the sheet: it goes once they are made (new-looks.ts). */
      readonly late?: true;
      /** A late look's range as format.md wrote it. */
      readonly named?: string;
      /** Its range ran past its rows as laid out by the rows the save inserts among them, and names the rows after
       * the insert (new-looks.ts pastRows). */
      readonly past?: true;
      /** Its line's shown words that the cells `to` lacked, each set there as that part of the look of `from`, which has them. */
      readonly copied?: {
        readonly words: readonly string[];
        readonly to: readonly string[];
        readonly from: string;
      };
    }
  /** One chart line: an add, an edit or a delete of sheet.chart, and its legend and labels laid on the op it parses to. */
  | {
      readonly kind: "chart";
      readonly sheet: string;
      readonly item: ChartItem;
      readonly look?: ChartLookIn;
      readonly from: From;
    }
  /**
   * A conditional format or a validation moved, grown, removed (`to` empty) or given new choices, the sheet's
   * filter buttons moved, or cells merged or parted: format op rules.
   */
  | {
      readonly kind: "rule";
      readonly sheet: string;
      readonly rule: {
        readonly kind: "conditional" | "validation" | "filter" | "merge";
        readonly from: readonly Area[];
        /** Which of the sheet's rules on those cells it is, from 0; undefined: the first. */
        readonly nth?: number;
        readonly to: readonly Area[];
        /** The list's new formula1 (lists.ts). */
        readonly list?: string;
        /** What its cells take from now on, and the words beside them (takes-words.ts). */
        readonly takes?: CellsTake;
        readonly says?: TakesSaid;
        /** A colour rule made, or a standing one's rules in other words, and the priority a new one takes. */
        readonly make?: readonly (NewRule | null)[];
        readonly first?: number;
      };
      /** Its new range names the rows as the save's inserts leave them, so it goes after them (late-rules.ts). */
      readonly late?: true;
      readonly from: From;
    }
  /** A block's rows sorted, its addresses the file's once every other line is written (sort-lines.ts). */
  | { readonly kind: "sort"; readonly sheet: string; readonly op: SortRows; readonly from: From };

/** A sort line of a sheet's file, which is held against the sheet as the save's other lines leave it. */
export interface SortLine {
  readonly sheet: string;
  readonly ask: SortAsked;
  readonly from: From;
}

/** A line the save did not write, with the whole reason and what to write instead. */
export interface Problem {
  readonly file: string;
  readonly line: number | null;
  readonly text: string;
  readonly why: string;
  /** The lines under it that the same words are about. */
  readonly also?: readonly number[];
  /**
   * The folder keeps no line of the file for it: the line names a cell whose number the save's inserts change, so the
   * folder shows it laid out anew, or the agent removed it, and `line` is the layout's.
   */
  readonly anew?: true;
  /**
   * Another line of the file writes what its lines name: the folder never lays them in that line's place, but under a
   * heading of their own, or the receipt quotes them.
   */
  readonly second?: true;
  /** The line of the unread insert line it waits with: the folder keeps it under that one or not at all. */
  readonly under?: number;
  /** The words of a look line it is about: the save writes the line's others. */
  readonly words?: readonly string[];
  /** The agent is to write the line again from the receipt, which quotes it whole. */
  readonly whole?: true;
  /** The new row's cell it is about, whose row goes in without it: its address in the numbers of the row's run. */
  readonly cell?: { readonly at: string; readonly after: number };
  /** Every line of the file's sheet waits, those of format.md and charts.md too: the folder keeps them as written. */
  readonly waits?: true;
  /** The agent took the sheet out of book.md, and it stays: a heading of it the agent took out too is laid out again. */
  readonly going?: true;
  /** A fault of ao's reading, and of nothing the line says: who takes no file but a whole one takes none then. */
  readonly fault?: true;
}

/** A new line's cell or note, or a formula that names new lines, which goes once the insert has made them. */
export const newLine = (e: SheetEdit): e is Extract<SheetEdit, { kind: "set" | "note" }> =>
  ((e.kind === "set" || e.kind === "note") && e.under !== undefined) || (e.kind === "set" && e.left === true);

/** A new line's cell or note, or a look or rule over lines an insert adds: each goes once the inserts are made. */
export const goesLate = (e: SheetEdit): boolean =>
  newLine(e) || ((e.kind === "look" || e.kind === "rule" || e.kind === "view") && e.late === true);

/** A file's reading: the edits it asks for, the lines no save writes, and what the receipt says besides. */
export interface Collected {
  readonly edits: SheetEdit[];
  readonly problems: Problem[];
  readonly notes?: readonly string[];
  readonly sorts?: readonly SortLine[];
}

/** What a cell's laid-out text says it holds, as the tools' expect takes it: the value it shows or its formula. */
export function expectOf(text: string): Expect | null {
  if (text === "") return null;
  const t = text.startsWith("→") ? text.slice(1).trim() : text;
  if (t.startsWith("=")) {
    const v = typed(t);
    return v.kind === "value" && typeof v.value === "string" ? v.value : t;
  }
  const v = typed(t);
  if (v.kind !== "value") return v.kind === "text" ? v.value : t;
  const x = v.value;
  if (x === null || typeof x !== "object") return x;
  return "text" in x ? x.text : "date" in x ? x.date : x.number;
}
