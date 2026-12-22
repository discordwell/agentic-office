// Whether a formula whose tokens read is one Excel can enter: a value where one goes and an operator between two. The
// tokenizer passes "A2+*B2", "1+" and "=A2" on, and a file that holds one is a file Excel repairs, the formula lost. A
// space between two references is their intersection and a comma in parentheses their union, so both pass, and so does
// an argument left out.
import type { Token, Tokens } from "./syntax.ts";

export interface Misplaced {
  /** The character, from 0, where the formula stops being one. */
  readonly at: number;
  readonly why: string;
}

const NO_VALUE = "an operator or a sign with no value before it";
const NOTHING_AFTER = "nothing where a value goes";
const NO_OPERATOR = "two values with no operator between them";

type Within = "call" | "group" | "list";

/** Reads tokens left to right, knowing only what stands before each. */
class Reader {
  readonly #text: string;
  #within: Within[] = [];
  /** The last token that is no space, and whether a space stands after it. */
  #prev: Token | undefined;
  #spaced = false;
  /** A value goes next: at the start, after an operator, a comma or an opening. */
  #wants = true;

  constructor(text: string) {
    this.#text = text;
  }

  /** What is wrong with the next token, or null. */
  next(k: Token): Misplaced | null {
    if (k.kind === "space") {
      this.#spaced = true;
      return null;
    }
    const why = this.#read(k);
    this.#prev = k;
    this.#spaced = false;
    return why === null ? null : { at: k.start, why };
  }

  end(): Misplaced | null {
    return this.#wants ? { at: this.#prev?.end ?? 0, why: NOTHING_AFTER } : null;
  }

  #read(k: Token): string | null {
    switch (k.kind) {
      case "op":
        return this.#operator(this.#text.slice(k.start, k.end));
      case "open":
        return this.#open();
      case "brace_open":
        return this.#value(() => this.#into("list"));
      case "close":
      case "brace_close":
        return this.#close();
      case "comma":
      case "semicolon":
        return this.#part();
      case "func":
        return this.#value(() => undefined);
      default:
        return this.#value(() => (this.#wants = false));
    }
  }

  #into(place: Within): void {
    this.#within.push(place);
    this.#wants = true;
  }

  /** A value, or the start of one: where an operator goes instead, only a space before it makes it an intersection. */
  #value(then: () => void): string | null {
    if (!this.#wants && !this.#spaced) return NO_OPERATOR;
    if (!this.#wants && !this.#refers()) return NO_OPERATOR;
    then();
    return null;
  }

  /** Whether the value just read may be cells, which another after a space meets. */
  #refers(): boolean {
    return this.#prev?.kind === "ref" || this.#prev?.kind === "close" || this.#prev?.kind === "op";
  }

  #open(): string | null {
    if (this.#prev?.kind === "func") this.#into("call");
    // LAMBDA(x,x+1)(2) calls what the first parentheses give.
    else if (!this.#wants && this.#prev?.kind === "close") this.#into("call");
    else return this.#value(() => this.#into("group"));
    return null;
  }

  #close(): string | null {
    const place = this.#within.pop();
    if (this.#wants && !(place === "call" && this.#empty())) return NOTHING_AFTER;
    this.#wants = false;
    return null;
  }

  #part(): string | null {
    if (this.#wants && !(this.#within.at(-1) === "call" && this.#empty())) return NOTHING_AFTER;
    this.#wants = true;
    return null;
  }

  /** Nothing yet of the argument it stands in, which may be left out. */
  #empty(): boolean {
    return this.#prev?.kind === "open" || this.#prev?.kind === "comma";
  }

  #operator(op: string): string | null {
    if (this.#wants) return op === "+" || op === "-" || op === "@" ? null : NO_VALUE;
    if (op !== "%" && op !== "#") this.#wants = true;
    return null;
  }
}

/** The first place where the formula stops being one, or null where it is one. */
export function misplaced(t: Tokens): Misplaced | null {
  const r = new Reader(t.text);
  for (const k of t.list) {
    const wrong = r.next(k);
    if (wrong !== null) return wrong;
  }
  return t.list.every((k) => k.kind === "space") ? null : r.end();
}
