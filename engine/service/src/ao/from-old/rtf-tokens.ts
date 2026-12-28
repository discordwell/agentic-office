// A Rich Text file's tokens: its groups, its control words and its text, whose letters are bytes in the page of the
// font they are set in, or Unicode numbers each followed by letters for a program that reads none.

export type RtfToken =
  | { readonly kind: "open" | "close" | "star" }
  | { readonly kind: "word"; readonly word: string; readonly value: number | null }
  | { readonly kind: "text"; readonly text: string };

/** The code page of a font's \fcharset; a charset not here is the file's own page. */
const CHARSETS: Readonly<Record<number, string>> = {
  0: "windows-1252",
  2: "symbol",
  77: "macintosh",
  128: "shift_jis",
  129: "euc-kr",
  134: "gb18030",
  136: "big5",
  161: "windows-1253",
  162: "windows-1254",
  163: "windows-1258",
  177: "windows-1255",
  178: "windows-1256",
  186: "windows-1257",
  204: "windows-1251",
  222: "windows-874",
  238: "windows-1250",
};
const PAGES: Readonly<Record<number, string>> = {
  874: "windows-874",
  932: "shift_jis",
  936: "gb18030",
  949: "euc-kr",
  950: "big5",
  10000: "macintosh",
  65001: "utf-8",
};

/** A font of signs has no letters: a program that reads Unicode keeps each sign at F000 and its byte. */
const signs = (bytes: Uint8Array): string => String.fromCharCode(...Array.from(bytes, (c) => (c > SPACE ? 0xf000 + c : c)));
const decoded = (label: string, bytes: Uint8Array): string => (label === "symbol" ? signs(bytes) : decoder(label).decode(bytes));

function decoder(label: string): TextDecoder {
  try {
    return new TextDecoder(label);
  } catch {
    return new TextDecoder("windows-1252");
  }
}

const isLetter = (c: number): boolean => (c >= 0x61 && c <= 0x7a) || (c >= 0x41 && c <= 0x5a);
const isDigit = (c: number): boolean => c >= 0x30 && c <= 0x39;
const [OPEN, CLOSE, SLASH, CR, LF, SPACE, MINUS] = [0x7b, 0x7d, 0x5c, 0x0d, 0x0a, 0x20, 0x2d];

/** The letters' page, which a font sets for its group and the file for every font that sets none. */
class Pages {
  #file = "windows-1252";
  readonly #fonts = new Map<number, string>();
  #font = -1;
  readonly #outer: number[] = [];

  open(): void {
    this.#outer.push(this.#font);
  }
  close(): void {
    this.#font = this.#outer.pop() ?? -1;
  }
  see(word: string, value: number): void {
    if (word === "ansicpg") this.#file = PAGES[value] ?? `windows-${value}`;
    else if (word === "f" || word === "deff") this.#font = value;
    else if (word === "fcharset" && CHARSETS[value] !== undefined) this.#fonts.set(this.#font, CHARSETS[value]);
  }
  get label(): string {
    return this.#fonts.get(this.#font) ?? this.#file;
  }
}

/** Letters after a \u that stand for it where a program reads no Unicode, passed over; \uc sets how many. */
class Skips {
  #each = 1;
  readonly #outer: number[] = [];
  left = 0;

  open(): void {
    this.#outer.push(this.#each);
    this.left = 0;
  }
  close(): void {
    this.#each = this.#outer.pop() ?? 1;
    this.left = 0;
  }
  set(n: number): void {
    this.#each = n;
  }
  start(): void {
    this.left = this.#each;
  }
  /** Whether the next letter is one of those. */
  take(): boolean {
    return this.left > 0 && this.left-- > 0;
  }
}

export function* rtfTokens(b: Uint8Array): Generator<RtfToken> {
  const [pages, skips] = [new Pages(), new Skips()];
  const letters: number[] = [];
  const said = function* (): Generator<RtfToken> {
    if (letters.length > 0) yield { kind: "text", text: decoded(pages.label, new Uint8Array(letters.splice(0))) };
  };
  let p = 0;
  while (p < b.length) {
    const c = b[p] ?? 0;
    if (c === OPEN || c === CLOSE) {
      yield* said();
      const into = c === OPEN;
      for (const s of [pages, skips]) into ? s.open() : s.close();
      yield { kind: into ? "open" : "close" };
      p++;
    } else if (c === CR || c === LF) p++;
    else if (c !== SLASH) {
      if (!skips.take()) letters.push(c);
      p++;
    } else if (isLetter(b[p + 1] ?? 0)) {
      yield* said();
      const w = wordAt(b, p + 1);
      p = w.end;
      if (w.word === "bin") p += Math.max(0, w.value ?? 0);
      else if (w.word === "uc") skips.set(w.value ?? 1);
      else if (w.word === "u") {
        skips.start();
        yield { kind: "text", text: String.fromCharCode((w.value ?? 0) & 0xffff) };
      } else {
        pages.see(w.word, w.value ?? 0);
        yield { kind: "word", word: w.word, value: w.value };
      }
    } else {
      const sign = String.fromCharCode(b[p + 1] ?? 0);
      if (sign === "'") {
        if (!skips.take()) letters.push(Number.parseInt(String.fromCharCode(b[p + 2] ?? 0, b[p + 3] ?? 0), 16) || 0x20);
        p += 4;
        continue;
      }
      p += 2;
      if (sign === "*") yield { kind: "star" };
      else if (!skips.take()) letters.push(...SIGNED(sign));
    }
  }
  yield* said();
}

/** The letters of a control sign: \~ a space, \_ a hyphen, an escaped brace or stroke itself, \- none. */
const SIGNED = (sign: string): number[] =>
  sign === "~" ? [SPACE] : sign === "_" ? [MINUS] : "{}\\".includes(sign) ? [sign.charCodeAt(0)] : [];

/** The control word whose letters begin at `p`: its number, and where what follows it begins, a space after it gone. */
function wordAt(b: Uint8Array, p: number): { readonly word: string; readonly value: number | null; readonly end: number } {
  let end = p;
  while (isLetter(b[end] ?? 0)) end++;
  const word = String.fromCharCode(...b.subarray(p, end));
  const from = end;
  if (b[end] === MINUS && isDigit(b[end + 1] ?? 0)) end++;
  while (isDigit(b[end] ?? 0)) end++;
  const value = end === from ? null : Number(String.fromCharCode(...b.subarray(from, end)));
  return { word, value, end: b[end] === SPACE ? end + 1 : end };
}
