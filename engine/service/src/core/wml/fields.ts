// Complex fields (ECMA-376 17.16.18): a begin marker, the instruction, a separate marker, the last result, and an
// end marker, each in its own run, possibly across paragraphs. Only the outermost field becomes one piece; a field
// nested in its result is part of that result.
import type { Piece, Revision } from "./model.ts";

interface OpenField {
  instr: string;
  phase: "instr" | "result";
  result: Piece[];
  readonly at: number;
  readonly revs: readonly Revision[];
  depth: number;
  readonly box: boolean | null;
}

export type FieldEvent = "begin" | "separate" | "end";

export class FieldReader {
  private open: OpenField | null = null;

  /** True while a field is open: its pieces go to sink(), not to the paragraph. */
  get active(): boolean {
    return this.open !== null;
  }

  /** True while a field inside the open one is open: its markers leave the reader where it reads. */
  get nested(): boolean {
    return this.open !== null && this.open.depth > 1;
  }

  /** Where a piece read now belongs: the open field's result, nowhere (its instruction), or null for no field. */
  sink(): Piece[] | "drop" | null {
    const f = this.open;
    if (f === null) return null;
    return f.phase === "result" ? f.result : "drop";
  }

  instruction(text: string): void {
    const f = this.open;
    if (f !== null && f.depth === 1 && f.phase === "instr") f.instr += text;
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
      if (f === null)
        this.open = { instr: "", phase: "instr", result: [], at: run, revs, depth: 1, box };
      else f.depth++;
      return null;
    }
    if (f === null) return null;
    if (event === "separate") {
      if (f.depth === 1) f.phase = "result";
      return null;
    }
    f.depth--;
    if (f.depth > 0) return null;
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
      instr: f.instr.trim(),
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
