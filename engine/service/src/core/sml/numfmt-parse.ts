// A number-format code as sections of tokens, by Microsoft's "Number format codes" and "Review guidelines for
// customizing a number format" pages: up to four sections split by ";", quoted and escaped literals, "_" spacing,
// "*" fills, colours, conditions, locale and currency brackets, digit placeholders, and date and time codes.
export type Tok =
  | { readonly k: "lit"; readonly s: string }
  | { readonly k: "space" }
  | { readonly k: "fill" }
  | { readonly k: "digit"; readonly ch: "0" | "#" | "?" }
  /** A digit 1 to 9 written bare: a fixed denominator after "/", else a literal. */
  | { readonly k: "fixed"; readonly ch: string }
  | { readonly k: "point" }
  | { readonly k: "comma" }
  | { readonly k: "percent" }
  | { readonly k: "exp"; readonly sign: "+" | "-"; readonly letter: "E" | "e" }
  | { readonly k: "slash" }
  | { readonly k: "at" }
  | { readonly k: "general" }
  /** y, m, d, h or s with its run length. */
  | { readonly k: "date"; readonly unit: "y" | "m" | "d" | "h" | "s"; readonly n: number }
  | { readonly k: "elapsed"; readonly unit: "h" | "m" | "s"; readonly n: number }
  | { readonly k: "ampm"; readonly am: string; readonly pm: string }
  /** Digits of a second after "." in a time: ss.00. */
  | { readonly k: "sub"; readonly n: number }
  | { readonly k: "unsupported"; readonly what: string };
export interface Condition {
  readonly op: "<" | "<=" | ">" | ">=" | "=" | "<>";
  readonly value: number;
}
export interface Section {
  readonly toks: readonly Tok[];
  readonly cond: Condition | null;
  /** Any date or time token. */
  readonly isDate: boolean;
}

const COLORS = new Set(["black", "blue", "cyan", "green", "magenta", "red", "white", "yellow"]);
const DATE_LETTERS = new Set(["y", "m", "d", "h", "s"]);

/** The code's sections, split on ";" outside quotes, brackets and escapes. */
export function splitSections(code: string): string[] {
  const out: string[] = [];
  let at = 0;
  for (let i = 0; i < code.length; i++) {
    const c = code[i];
    if (c === '"') {
      const close = code.indexOf('"', i + 1);
      i = close === -1 ? code.length : close;
    } else if (c === "[") {
      const close = code.indexOf("]", i + 1);
      i = close === -1 ? code.length : close;
    } else if (c === "\\" || c === "_" || c === "*") i++;
    else if (c === ";") {
      out.push(code.slice(at, i));
      at = i + 1;
    }
  }
  out.push(code.slice(at));
  return out;
}

function conditionOf(body: string): Condition | null {
  const m = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)$/u.exec(body.trim());
  return m === null ? null : { op: m[1] as Condition["op"], value: Number(m[2]) };
}

/** A [...] group: a colour, a condition, elapsed time, or a locale or currency tag. */
function bracket(body: string): Tok | Condition | null {
  const lower = body.toLowerCase();
  if (COLORS.has(lower) || /^color\s*\d+$/u.test(lower)) return null;
  const cond = conditionOf(body);
  if (cond !== null) return cond;
  const elapsed = /^(h+|m+|s+)$/iu.exec(body);
  if (elapsed !== null) {
    const run = (elapsed[1] ?? "").toLowerCase();
    return { k: "elapsed", unit: run.charAt(0) as "h" | "m" | "s", n: run.length };
  }
  if (body.startsWith("$")) {
    const dash = body.indexOf("-");
    const symbol = dash === -1 ? body.slice(1) : body.slice(1, dash);
    const locale = dash === -1 ? "" : body.slice(dash + 1).toUpperCase();
    // [$-F800] and [$-F400] are the system's long date and time, which a file does not say.
    if (locale.startsWith("F800") || locale.startsWith("F400") || locale.startsWith("X-SYS"))
      return { k: "unsupported", what: `[${body}]` };
    return { k: "lit", s: symbol };
  }
  return { k: "unsupported", what: `[${body}]` };
}

function ampmAt(s: string, i: number): Extract<Tok, { k: "ampm" }> | null {
  const five = s.slice(i, i + 5);
  if (five.toUpperCase() === "AM/PM") return { k: "ampm", am: five.slice(0, 2), pm: five.slice(3) };
  const three = s.slice(i, i + 3);
  if (/^[aA]\/[pP]$/u.test(three)) return { k: "ampm", am: three.charAt(0), pm: three.charAt(2) };
  return null;
}

class SectionParser {
  readonly toks: Tok[] = [];
  cond: Condition | null = null;
  private i = 0;
  private readonly s: string;
  constructor(s: string) {
    this.s = s;
  }

  private run(ch: string): number {
    let n = 0;
    while (this.s.charAt(this.i + n).toLowerCase() === ch) n++;
    return n;
  }

  private letter(c: string): void {
    const lower = c.toLowerCase();
    const ampm = ampmAt(this.s, this.i);
    if (ampm !== null) {
      this.toks.push(ampm);
      this.i += ampm.am.length === 1 ? 3 : 5;
    } else if (DATE_LETTERS.has(lower)) {
      const n = this.run(lower);
      this.toks.push({ k: "date", unit: lower as "y" | "m" | "d" | "h" | "s", n });
      this.i += n;
    } else if ((c === "E" || c === "e") && "+-".includes(this.s.charAt(this.i + 1))) {
      this.toks.push({ k: "exp", sign: this.s.charAt(this.i + 1) as "+" | "-", letter: c });
      this.i += 2;
    } else if (this.s.slice(this.i, this.i + 7).toLowerCase() === "general") {
      this.toks.push({ k: "general" });
      this.i += 7;
    } else if ("bBgGeE".includes(c)) {
      // Buddhist years, eras and era years, which renderNumber does not draw.
      this.toks.push({ k: "unsupported", what: c });
      this.i++;
    } else {
      this.toks.push({ k: "lit", s: c });
      this.i++;
    }
  }

  /** "." right after seconds starts a fraction of a second: h:mm:ss.00, [ss].00, mmss.0. */
  private point(): void {
    const last = this.toks.at(-1);
    let n = 0;
    while (this.s.charAt(this.i + 1 + n) === "0") n++;
    if ((last?.k === "date" || last?.k === "elapsed") && last.unit === "s" && n > 0) {
      this.toks.push({ k: "sub", n });
      this.i += 1 + n;
    } else {
      this.toks.push({ k: "point" });
      this.i++;
    }
  }

  private quoted(): void {
    const close = this.s.indexOf('"', this.i + 1);
    const end = close === -1 ? this.s.length : close;
    this.toks.push({ k: "lit", s: this.s.slice(this.i + 1, end) });
    this.i = end + 1;
  }

  private group(): void {
    const close = this.s.indexOf("]", this.i + 1);
    const end = close === -1 ? this.s.length : close;
    const b = bracket(this.s.slice(this.i + 1, end));
    if (b !== null && "op" in b) this.cond = b;
    else if (b !== null) this.toks.push(b);
    this.i = end + 1;
  }

  private symbol(c: string): void {
    const simple: Record<string, Tok> = {
      "0": { k: "digit", ch: "0" },
      "#": { k: "digit", ch: "#" },
      "?": { k: "digit", ch: "?" },
      ",": { k: "comma" },
      "%": { k: "percent" },
      "/": { k: "slash" },
      "@": { k: "at" },
    };
    const tok = simple[c];
    this.toks.push(tok ?? (/^[1-9]$/u.test(c) ? { k: "fixed", ch: c } : { k: "lit", s: c }));
    this.i++;
  }

  parse(): Section {
    const s = this.s;
    while (this.i < s.length) {
      const c = s.charAt(this.i);
      if (c === '"') this.quoted();
      else if (c === "[") this.group();
      else if (c === "\\") {
        this.toks.push({ k: "lit", s: s.charAt(this.i + 1) });
        this.i += 2;
      } else if (c === "_") {
        this.toks.push({ k: "space" });
        this.i += 2;
      } else if (c === "*") {
        this.toks.push({ k: "fill" });
        this.i += 2;
      } else if (c === ".") this.point();
      else if (/\p{L}/u.test(c)) this.letter(c);
      else this.symbol(c);
    }
    const isDate = this.toks.some((t) => t.k === "date" || t.k === "elapsed" || t.k === "ampm");
    return { toks: this.toks, cond: this.cond, isDate };
  }
}

const LITERALS: Partial<Readonly<Record<Tok["k"], string>>> = {
  space: " ",
  fill: "",
  point: ".",
  comma: ",",
  slash: "/",
  percent: "%",
};

/** What a token draws as fixed text, or null for a token that stands for part of the value. */
export function literalOf(t: Tok): string | null {
  if (t.k === "lit") return t.s;
  if (t.k === "fixed") return t.ch;
  return LITERALS[t.k] ?? null;
}

/** A section of only a colour or a condition draws its number as General: NFC's [Red][<=100];[Blue][>100]. */
export function parseSection(text: string): Section {
  const s = new SectionParser(text).parse();
  return s.toks.length === 0 && text !== "" ? { ...s, toks: [{ k: "general" }] } : s;
}

export function parseCode(code: string): Section[] {
  return splitSections(code).map(parseSection);
}
