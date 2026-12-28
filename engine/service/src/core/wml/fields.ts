// Complex fields (ECMA-376 17.16.18): a begin marker, the instruction, a separate marker, the last result, and an
// end marker, each in its own run, possibly across paragraphs. Only the outermost field becomes one piece; a field
// nested in its result is part of that result, and one nested in its code is { its code } there, as Word shows codes.
// One that has not ended where its story does is no field, by the same clause, and what stands after it is read as if its
// markers were not there.
import { TOKEN } from "../xml/index.ts";
import type { FormData } from "./form-field.ts";
import type { Piece, Revision } from "./model.ts";
import { attr, type Named } from "./names.ts";

interface OpenField {
  /** The code read so far, then one entry for each field nested in it that is still open, the innermost last. */
  codes: string[];
  phase: "instr" | "result";
  result: Piece[];
  readonly at: number;
  readonly revs: readonly Revision[];
  /** The phase of each field open inside this one, the innermost last. */
  inner: ("instr" | "result")[];
  readonly data: FormData;
}

export type FieldEvent = "begin" | "separate" | "end";

/** True while what is read belongs to the open field's code: every open field is in its code. */
const inCode = (f: OpenField, inner: readonly ("instr" | "result")[] = f.inner): boolean =>
  f.phase === "instr" && inner.every((p) => p === "instr");
/** Adds to the code of the innermost field in code. */
const append = (f: OpenField, text: string): void => {
  f.codes.push(`${f.codes.pop() ?? ""}${text}`);
};

/** The begin markers whose field never ends, by their tokens. */
export function unendedFields(n: Named): readonly number[] {
  const open: number[] = [];
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:fldChar" || (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty)) continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") open.push(i);
    else if (type === "end") open.pop();
  }
  return open;
}

export class FieldReader {
  private open: OpenField | null = null;
  private readonly n: Named;
  private unended: ReadonlySet<number> | null = null;
  /** The run of the outermost field's separate marker, of the open field or the one that ended last; -1 for none. */
  separate = -1;
  /** How many markers it met whose field does not begin, or does not end, in the story. */
  loose = 0;

  constructor(n: Named) {
    this.n = n;
  }

  /** Whether the field that the begin marker at this token opens ever ends. */
  ends(begin: number): boolean {
    this.unended ??= new Set(unendedFields(this.n));
    if (this.unended.has(begin)) this.loose++;
    return !this.unended.has(begin);
  }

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
   * A field marker in the run at token `run`; `data`, a begin marker's form data. Returns the finished field when the
   * outermost one ends.
   */
  marker(
    event: FieldEvent,
    run: number,
    revs: readonly Revision[],
    data: FormData = {},
  ): Piece | null {
    const f = this.open;
    if (event === "begin") {
      if (f === null) {
        this.separate = -1;
        this.open = { codes: [""], phase: "instr", result: [], at: run, revs, inner: [], data };
      } else {
        if (inCode(f)) f.codes.push("");
        f.inner.push("instr");
      }
      return null;
    }
    if (f === null) {
      this.loose++;
      return null;
    }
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
      ...f.data,
    };
  }
}

/** The name a field's instruction starts with, as Word shows it: "PAGE", "REF", "HYPERLINK". */
export function fieldName(instr: string): string {
  const word = /^\s*([^\s\\]+)/.exec(instr)?.[1] ?? "";
  return word === "" ? "field" : word.toUpperCase();
}
