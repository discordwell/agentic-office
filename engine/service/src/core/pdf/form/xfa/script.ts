// An XFA calculate script read as plain arithmetic, never run: the field's own value set to an expression of numbers,
// field names, + - * /, brackets and FormCalc's Sum. JavaScript names a field's number as NAME.rawValue, FormCalc as
// NAME. A script that does anything else (a condition, a call, a path, two statements) is no arithmetic, and only the
// names its text quotes are kept, as a guess at what it reads.

/** Arithmetic over field names, before the names are bound to fields. */
export type NamedExpr =
  | { readonly t: "num"; readonly v: number }
  | { readonly t: "name"; readonly name: string }
  | {
      readonly t: "op";
      readonly op: "+" | "-" | "*" | "/";
      readonly l: NamedExpr;
      readonly r: NamedExpr;
    }
  | { readonly t: "neg"; readonly e: NamedExpr };

export type ScriptRead =
  | { readonly kind: "arithmetic"; readonly expr: NamedExpr }
  | { readonly kind: "other"; readonly names: readonly string[] };

type Token =
  | { readonly t: "num"; readonly v: number }
  | { readonly t: "name"; readonly v: string }
  | { readonly t: "sym"; readonly v: string };

const NAME = /^[A-Za-z_][\w]*(?:\[0\])?/u;
const NUMBER = /^(?:\d+(?:\.\d*)?|\.\d+)/u;

/** The script's text with its comments and a closing semicolon taken off; FormCalc's comments start with; or //. */
function bare(text: string, formCalc: boolean): string {
  const lines = text.split(/\r\n|\r|\n/u).map((l) => {
    const cut = formCalc ? l.replace(/(?:;|\/\/).*$/u, "") : l.replace(/\/\/.*$/u, "");
    return cut.trim();
  });
  return lines
    .filter((l) => l !== "")
    .join(" ")
    .replace(/;\s*$/u, "")
    .trim();
}

/** The tokens of an expression, or null at a character arithmetic has no use for. */
function tokens(s: string, js: boolean): Token[] | null {
  const out: Token[] = [];
  let rest = s;
  while (rest !== "") {
    const space = /^\s+/u.exec(rest);
    const num = NUMBER.exec(rest);
    const name = NAME.exec(rest);
    if (space !== null) rest = rest.slice(space[0].length);
    else if (num !== null) {
      out.push({ t: "num", v: Number(num[0]) });
      rest = rest.slice(num[0].length);
    } else if (name !== null) {
      const raw = name[0].replace(/\[0\]$/u, "");
      rest = rest.slice(name[0].length);
      const value = /^\.rawValue\b/u.exec(rest);
      if (js && value === null && raw.toLowerCase() !== "sum") return null;
      if (value !== null) rest = rest.slice(value[0].length);
      out.push({ t: "name", v: raw });
    } else if ("+-*/(),".includes(rest[0] ?? "")) {
      out.push({ t: "sym", v: rest[0] ?? "" });
      rest = rest.slice(1);
    } else return null;
  }
  return out;
}

/** A recursive-descent reader of + - * / with the usual precedence; FormCalc's Sum(a, b,...) is a sum. */
class Reader {
  private at = 0;
  private readonly ts: readonly Token[];
  private readonly formCalc: boolean;
  constructor(ts: readonly Token[], formCalc: boolean) {
    this.ts = ts;
    this.formCalc = formCalc;
  }
  done(): boolean {
    return this.at === this.ts.length;
  }
  private peek(v: string): boolean {
    const t = this.ts[this.at];
    return t?.t === "sym" && t.v === v;
  }
  sum(): NamedExpr | null {
    let l = this.product();
    while (l !== null && (this.peek("+") || this.peek("-"))) {
      const op = this.peek("+") ? "+" : "-";
      this.at++;
      const r = this.product();
      l = r === null ? null : { t: "op", op, l, r };
    }
    return l;
  }
  private product(): NamedExpr | null {
    let l = this.unary();
    while (l !== null && (this.peek("*") || this.peek("/"))) {
      const op = this.peek("*") ? "*" : "/";
      this.at++;
      const r = this.unary();
      l = r === null ? null : { t: "op", op, l, r };
    }
    return l;
  }
  private unary(): NamedExpr | null {
    if (this.peek("-")) {
      this.at++;
      const e = this.unary();
      return e === null ? null : { t: "neg", e };
    }
    if (this.peek("+")) this.at++;
    return this.atom();
  }
  private atom(): NamedExpr | null {
    const t = this.ts[this.at];
    if (t === undefined) return null;
    this.at++;
    if (t.t === "num") return { t: "num", v: t.v };
    if (t.t === "name" && t.v.toLowerCase() === "sum" && this.formCalc && this.peek("("))
      return this.sumCall();
    if (t.t === "name") return { t: "name", name: t.v };
    if (t.v !== "(") return null;
    const e = this.sum();
    if (e === null || !this.peek(")")) return null;
    this.at++;
    return e;
  }
  private sumCall(): NamedExpr | null {
    this.at++;
    const args: NamedExpr[] = [];
    for (;;) {
      const e = this.sum();
      if (e === null) return null;
      args.push(e);
      if (this.peek(",")) this.at++;
      else break;
    }
    if (!this.peek(")")) return null;
    this.at++;
    const [first, ...rest] = args;
    return first === undefined ? null : rest.reduce((l, r) => ({ t: "op", op: "+", l, r }), first);
  }
}

/**
 * A calculate script of the field named `own`: `contentType` says JavaScript, else it is FormCalc. A first
 * `own.rawValue =`, `this.rawValue =` or FormCalc's `$ =` sets the field, as the expression's value alone does.
 */
export function readScript(text: string, contentType: string | null, own: string): ScriptRead {
  const js = contentType !== null && /javascript/iu.test(contentType);
  const s = bare(text, !js);
  const names = [...new Set(s.match(/[A-Za-z_]\w*/gu) ?? [])].filter((n) => n !== "rawValue");
  const other: ScriptRead = { kind: "other", names };
  const target = new RegExp(
    `^(?:this|${own.replace(/[^\w]/gu, "")}(?:\\[0\\])?|\\$)(?:\\.rawValue)?\\s*=(?!=)`,
    "u",
  );
  const m = target.exec(s);
  const body = m === null ? s : s.slice(m[0].length);
  if (/[;=<>!&|?:{}"']/u.test(body)) return other;
  const ts = tokens(body, js);
  if (ts === null || ts.length === 0) return other;
  const reader = new Reader(ts, !js);
  const expr = reader.sum();
  return expr !== null && reader.done() ? { kind: "arithmetic", expr } : other;
}
