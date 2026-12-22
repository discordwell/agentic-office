// The file's prefixes: newer functions carry _xlfn. or _xlfn._xlws., LET's and LAMBDA's parameters _xlpm., and the
// operators @ and # are written as _xlfn.SINGLE( ) and _xlfn.ANCHORARRAY( ). A person sees none of them. They are
// added on write from FUNCTION_CATALOG only, and stripped on read.
import { FUNCTION_CATALOG } from "@agentic-office/contracts";
import { callsOf, soleToken, type Call } from "./calls.ts";
import type { Target, Token, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";

const PREFIX = /^(?:_xlfn\.|_xlws\.|_xludf\.)+/iu;
const PARAM = /^_xlpm\./iu;
const SINGLE = "SINGLE";
const ANCHOR = "ANCHORARRAY";

/** A function's name as the catalog keys it: upper case, with no prefix. */
export function functionName(raw: string): string {
  return raw.replace(PREFIX, "").toUpperCase();
}

interface Walk {
  readonly tokens: Tokens;
  readonly calls: ReadonlyMap<number, Call>;
  /** A group's "(" to its ")". */
  readonly closes: ReadonlyMap<number, number>;
}

function walkOf(tokens: Tokens): Walk {
  const calls = new Map(callsOf(tokens.list).map((c) => [c.func, c]));
  const closes = new Map<number, number>();
  const open: number[] = [];
  tokens.list.forEach((t, i) => {
    if (t.kind === "open") open.push(i);
    if (t.kind === "close") closes.set(open.pop() ?? -1, i);
  });
  return { tokens, calls, closes };
}

const raw = (w: Walk, t: Token): string => w.tokens.text.slice(t.start, t.end);


type NameToken = Extract<Token, { kind: "ref" }> & {
  readonly target: Extract<Target, { kind: "name" }>;
};

function isName(t: Token | undefined): t is NameToken {
  return t?.kind === "ref" && t.prefix === null && t.target.kind === "name";
}

/** The inside of _xlfn.SINGLE( ) as the operand of @: bare when it is one reference, call or group. */
function single(w: Walk, call: Call, inner: string): string {
  const list = w.tokens.list;
  let first = call.open + 1;
  let last = call.close - 1;
  while (first < call.close && list[first]?.kind === "space") first++;
  while (last > first && list[last]?.kind === "space") last--;
  const head = list[first];
  if (head?.kind === "ref" && first === last) return `@${inner}`;
  const end = head?.kind === "func" ? w.calls.get(first)?.close : w.closes.get(first);
  return end === last ? `@${inner}` : `@(${inner})`;
}

function shownRange(w: Walk, from: number, to: number): string {
  const list = w.tokens.list;
  let out = "";
  for (let i = from; i < to; i++) {
    const t = list[i];
    if (t === undefined) break;
    const call = t.kind === "func" && PREFIX.test(t.name) ? w.calls.get(i) : undefined;
    const name = call === undefined || t.kind !== "func" ? "" : functionName(t.name);
    if (call !== undefined && (name === SINGLE || name === ANCHOR)) {
      const inner = shownRange(w, call.open + 1, call.close);
      out += name === SINGLE ? single(w, call, inner) : `${inner}#`;
      i = call.close;
    } else if (t.kind === "func") out += t.name.replace(PREFIX, "");
    else if (isName(t) && PARAM.test(t.target.name)) out += t.target.name.replace(PARAM, "");
    else out += raw(w, t);
  }
  return out;
}

/** The formula as a person sees it, with no prefix. A formula the tokenizer cannot read is shown as stored. */
export function shownFormula(stored: string): string {
  const t = tokenizeFormula(stored);
  return t.ok ? shownRange(walkOf(t.tokens), 0, t.tokens.list.length) : stored;
}

/** Name tokens that a LET or LAMBDA around them binds as a parameter. */
function parameters(w: Walk): Set<number> {
  const list = w.tokens.list;
  const out = new Set<number>();
  for (const call of w.calls.values()) {
    const f = list[call.func];
    const kind = f?.kind === "func" ? functionName(f.name) : "";
    if (kind !== "LET" && kind !== "LAMBDA") continue;
    const bound = new Set<string>();
    call.args.slice(0, -1).forEach((arg, k) => {
      const sole = soleToken(list, arg);
      const t = sole === null ? undefined : list[sole];
      if ((kind === "LAMBDA" || k % 2 === 0) && isName(t)) bound.add(t.target.name.toLowerCase());
    });
    for (let i = call.open + 1; i < call.close; i++) {
      const t = list[i];
      if (isName(t) && bound.has(t.target.name.toLowerCase()) && !PARAM.test(t.target.name))
        out.add(i);
    }
  }
  return out;
}

/** The operand of a unary @ that starts at token `at`: one reference, one call, or a group's inside. */
function operand(
  w: Walk,
  at: number,
): { readonly from: number; readonly to: number; readonly next: number } | null {
  const t = w.tokens.list[at];
  if (t?.kind === "ref") return { from: at, to: at + 1, next: at + 1 };
  const close =
    t?.kind === "func" ? w.calls.get(at)?.close : t?.kind === "open" ? w.closes.get(at) : undefined;
  if (close === undefined) return null;
  return t?.kind === "open"
    ? { from: at + 1, to: close, next: close + 1 }
    : { from: at, to: close + 1, next: close + 1 };
}

function storedRange(w: Walk, params: ReadonlySet<number>, from: number, to: number): string {
  const list = w.tokens.list;
  let out = "";
  for (let i = from; i < to; i++) {
    const t = list[i];
    if (t === undefined) break;
    const next = list[i + 1];
    const at = t.kind === "op" && raw(w, t) === "@" ? operand(w, i + 1) : null;
    if (at !== null) {
      out += `_xlfn.SINGLE(${storedRange(w, params, at.from, at.to)})`;
      i = at.next - 1;
    } else if (t.kind === "ref" && next?.kind === "op" && raw(w, next) === "#") {
      out += `_xlfn.ANCHORARRAY(${raw(w, t)})`;
      i++;
    } else if (t.kind === "func") {
      const entry = FUNCTION_CATALOG.functions.get(functionName(t.name));
      out += entry === undefined ? t.name : `${entry.prefix ?? ""}${t.name.replace(PREFIX, "")}`;
    } else out += params.has(i) ? `_xlpm.${raw(w, t)}` : raw(w, t);
  }
  return out;
}

/**
 * The formula as the file holds it: each function of the catalog under the prefix it names, or under none, whichever was
 * typed. Text the tokenizer cannot read stays.
 */
export function storedFormula(shown: string): string {
  const t = tokenizeFormula(shown);
  if (!t.ok) return shown;
  const w = walkOf(t.tokens);
  return storedRange(w, parameters(w), 0, t.tokens.list.length);
}

/** The functions a stored formula calls by the name a person types where the file holds them under a prefix, which Excel does not know then. */
export function unprefixedIn(stored: string): string[] {
  const t = tokenizeFormula(stored);
  if (!t.ok) return [];
  const names = t.tokens.list.flatMap((x) => (x.kind === "func" && !PREFIX.test(x.name) ? [functionName(x.name)] : []));
  return [...new Set(names)].filter((n) => (FUNCTION_CATALOG.functions.get(n)?.prefix ?? null) !== null);
}
