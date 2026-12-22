// Complex fields (ECMA-376 17.16.18): a begin marker, the instruction, a separate marker, the last result, and an
// end marker, each in its own run, possibly across paragraphs. Only the outermost field becomes one piece; a field
// nested in its result is part of that result, and one nested in its code is { its code } there, as Word shows codes.
import type { Piece, Revision } from "./model.ts";

interface OpenField {
  /** The code read so far, then one entry for each field nested in it that is still open, the innermost last. */
  codes: string[];
  phase: "instr" | "result";
  result: Piece[];
  readonly at: number;
  readonly revs: readonly Revision[];
  /** The phase of each field open inside this one, the innermost last. */
  inner: ("instr" | "result")[];
  readonly box: boolean | null;
}

export type FieldEvent = "begin" | "separate" | "end";

/** True while what is read belongs to the open field's code: every open field is in its code. */
const inCode = (f: OpenField, inner: readonly ("instr" | "result")[] = f.inner): boolean =>
  f.phase === "instr" && inner.every((p) => p === "instr");
/** Adds to the code of the innermost field in code. */
const append = (f: OpenField, text: string): void => {
  f.codes.push(`${f.codes.pop() ?? ""}${text}`);
};

export class FieldReader {
  private open: OpenField | null = null;
  /** The run of the outermost field's separate marker, of the open field or the one that ended last; -1 for none. */
  separate = -1;

  /** True while a field is open: its pieces go to sink(), not to the paragraph. */
  get active(): boolean {
    return this.open !== null;
  }

  /** True while a field inside the open one is open: its markers leave the reader where it reads. */
  get nested(): boolean {
    return this.open !== null && this.open.inner.length > 0;
  }

  /** Where a piece read now belongs: the open field's result, nowhere (its instruction), or null for no field. */
  sink(): Piece[] | "drop" | null {
    const f = this.open;
    if (f === null) return null;
    return f.phase === "result" ? f.result : "drop";
  }

  instruction(text: string): void {
    const f = this.open;
    if (f !== null && inCode(f)) append(f, text);
  }

  /**
   * A field marker in the run at token `run`; `box`, a begin marker's form check box state. Returns the finished field
   * when the outermost one ends.
   */
  marker(
    event: FieldEvent,
    run: number,
    revs: readonly Revision[],
    box: boolean | null = null,
  ): Piece | null {
    const f = this.open;
    if (event === "begin") {
      if (f === null) {
        this.separate = -1;
        this.open = { codes: [""], phase: "instr", result: [], at: run, revs, inner: [], box };
      } else {
        if (inCode(f)) f.codes.push("");
        f.inner.push("instr");
      }
      return null;
    }
    if (f === null) return null;
    if (event === "separate") {
      if (f.inner.length > 0) f.inner[f.inner.length - 1] = "result";
      else {
        f.phase = "result";
        this.separate = run;
      }
      return null;
    }
    if (f.inner.length > 0) {
      if (inCode(f, f.inner.slice(0, -1))) append(f, `{ ${(f.codes.pop() ?? "").trim()} }`);
      f.inner.pop();
      return null;
    }
    this.open = null;
    return this.piece(f, run);
  }

  /** At a paragraph's end: the open field's part in this paragraph, which goes on in the next one. */
  flush(): Piece | null {
    const f = this.open;
    if (f === null) return null;
    const piece = this.piece(f, -1);
    this.open = { ...f, result: [] };
    return piece;
  }

  private piece(f: OpenField, end: number): Piece {
    return {
      k: "field",
      construct: "field.complex",
      instr: f.codes.join("").trim(),
      result: f.result,
      at: f.at,
      end,
      revs: f.revs,
      ...(f.box === null ? {} : { box: f.box }),
    };
  }
}

/** The name a field's instruction starts with, as Word shows it: "PAGE", "REF", "HYPERLINK". */
export function fieldName(instr: string): string {
  const word = /^\s*([^\s\\]+)/.exec(instr)?.[1] ?? "";
  return word === "" ? "field" : word.toUpperCase();
}
