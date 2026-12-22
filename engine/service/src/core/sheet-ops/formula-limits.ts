// The limits Excel sets a formula ("Excel specifications and limits"): 8,192 characters, 64 levels of functions one
// inside the other, 255 arguments a function, 255 characters a text in quotes. Excel opens no file with a formula past one, so none is
// written.
import { callsOf, type Token, type Tokens } from "../formula/index.ts";

const [CHARACTERS, LEVELS, ARGUMENTS, QUOTED] = [8_192, 64, 255, 255];

/** The limit a formula is past, as the refusal names it, and where; null for a formula within them all. */
export function pastLimit(t: Tokens): { readonly at: number; readonly problem: string } | null {
  if (t.text.length > CHARACTERS) return { at: CHARACTERS, problem: "too_many_characters" };
  // Each bracket open at a token, true for a function's.
  const open: boolean[] = [];
  let levels = 0;
  let before: Token | undefined;
  for (const k of t.list) {
    if (k.kind === "open") {
      const call = before?.kind === "func";
      open.push(call);
      if (call) levels++;
      if (levels > LEVELS + 1) return { at: before?.start ?? k.start, problem: "too_many_levels" };
    } else if (k.kind === "close" && open.pop() === true) levels--;
    if (k.kind === "string" && t.text.slice(k.start + 1, k.end - 1).replaceAll('""', '"').length > QUOTED)
      return { at: k.start, problem: "too_long_a_text" };
    if (k.kind !== "space") before = k;
  }
  const wide = callsOf(t.list).find((c) => c.args.length > ARGUMENTS);
  return wide === undefined ? null : { at: t.list[wide.func]?.start ?? 0, problem: "too_many_arguments" };
}
