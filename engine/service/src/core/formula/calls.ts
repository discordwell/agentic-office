// Function calls in a token list: where each call's parentheses are and where each of its arguments lies. A comma
// inside a group's own parentheses or inside an array constant separates no arguments.
import type { Token } from "./syntax.ts";

/** Token indexes. args are [start, end) ranges between the parentheses; a call with nothing inside has none. */
export interface Call {
  readonly func: number;
  readonly open: number;
  readonly close: number;
  readonly args: readonly (readonly [number, number])[];
}

interface Frame {
  readonly kind: "call" | "group" | "array";
  readonly func: number;
  readonly open: number;
  readonly args: (readonly [number, number])[];
  argStart: number;
}

function blank(list: readonly Token[], from: number, to: number): boolean {
  for (let i = from; i < to; i++) if (list[i]?.kind !== "space") return false;
  return true;
}

/** Every call of a token list the tokenizer balanced, in order of their closing parenthesis. */
export function callsOf(list: readonly Token[]): Call[] {
  const calls: Call[] = [];
  const stack: Frame[] = [];
  list.forEach((t, i) => {
    const top = stack.at(-1);
    if (t.kind === "open") {
      const call = list[i - 1]?.kind === "func";
      stack.push({
        kind: call ? "call" : "group",
        func: i - 1,
        open: i,
        args: [],
        argStart: i + 1,
      });
    } else if (t.kind === "brace_open") {
      stack.push({ kind: "array", func: -1, open: i, args: [], argStart: i + 1 });
    } else if (t.kind === "brace_close") {
      stack.pop();
    } else if (t.kind === "comma" && top?.kind === "call") {
      top.args.push([top.argStart, i]);
      top.argStart = i + 1;
    } else if (t.kind === "close") {
      stack.pop();
      if (top?.kind !== "call") return;
      const only = top.args.length === 0 && blank(list, top.argStart, i);
      if (!only) top.args.push([top.argStart, i]);
      calls.push({ func: top.func, open: top.open, close: i, args: top.args });
    }
  });
  return calls;
}

/** The one token of a range that is not a space, or null when it holds none or several. */
export function soleToken(list: readonly Token[], range: readonly [number, number]): number | null {
  let found: number | null = null;
  for (let i = range[0]; i < range[1]; i++) {
    if (list[i]?.kind === "space") continue;
    if (found !== null) return null;
    found = i;
  }
  return found;
}
