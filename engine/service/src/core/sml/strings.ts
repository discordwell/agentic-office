// Shared strings (ECMA-376 Part 1) and the text of an inline string. A string item's value is its own <t> and the <t>
// of each <r> run; a phonetic run (<rPh>) is reading aid, not value, and stays only in the bytes. ST_Xstring's _xHHHH_
// escapes are decoded, so _x000D_ reads as a carriage return and _x005F_ as an underscore.
import type { PartName } from "@agentic-office/types";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { SharedStrings } from "./model.ts";
import { attr, int, isEl, kids } from "./xml.ts";

const ESCAPE = /_x([0-9A-Fa-f]{4})_/gu;

export function decodeXstring(s: string): string {
  return s.includes("_x")
    ? s.replace(ESCAPE, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)))
    : s;
}

/** The same with every line's end as \n: a header's Excel writes as _x000D_, openpyxl as _x000a_. */
export const decodedLines = (s: string): string => decodeXstring(s).replace(/\r\n?/gu, "\n");

/** The value of an <si> or <is>, and whether a run of it carries its own font. */
export function stringItem(
  t: XmlTokens,
  i: number,
): { readonly text: string; readonly rich: boolean } {
  let text = "";
  let rich = false;
  for (const c of childElements(t, i)) {
    if (isEl(t, c, "t")) text += textContent(t, c);
    else if (isEl(t, c, "r")) {
      const tt = kids(t, c, "t");
      for (const x of tt) text += textContent(t, x);
      if (kids(t, c, "rPr").length > 0) rich = true;
    }
  }
  return { text: decodeXstring(text), rich };
}

class Strings implements SharedStrings {
  readonly part: PartName | null;
  readonly count: number | null;
  readonly unique: number;
  readonly #texts: readonly string[];
  readonly #rich: ReadonlySet<number>;
  #index: Map<string, number> | null = null;

  constructor(part: PartName | null, count: number | null, texts: string[], rich: Set<number>) {
    this.part = part;
    this.count = count;
    this.unique = texts.length;
    this.#texts = texts;
    this.#rich = rich;
  }

  text(i: number): string | undefined {
    return this.#texts[i];
  }

  /** The first plain item with this text: a write reuses it. */
  indexOf(s: string): number | undefined {
    if (this.#index === null) {
      this.#index = new Map();
      this.#texts.forEach((x, k) => {
        if (!this.#rich.has(k) && !this.#index?.has(x)) this.#index?.set(x, k);
      });
    }
    return this.#index.get(s);
  }

  isRich(i: number): boolean {
    return this.#rich.has(i);
  }
}

/** Whether each string of `was` is in `now` at its place: a write puts new ones after them all. */
export function goesOn(was: SharedStrings, now: SharedStrings): boolean {
  if (was === now) return true;
  if (was.unique > now.unique) return false;
  for (let i = 0; i < was.unique; i++) if (was.text(i) !== now.text(i) || was.isRich(i) !== now.isRich(i)) return false;
  return true;
}

export const NO_STRINGS: SharedStrings = new Strings(null, null, [], new Set());

export function readSharedStrings(t: XmlTokens, part: PartName): SharedStrings | string {
  if (!isEl(t, t.root, "sst"))
    return `${part}: the root is <${localName(tagName(t, t.root))}>, not <sst>`;
  const texts: string[] = [];
  const rich = new Set<number>();
  for (const si of kids(t, t.root, "si")) {
    const item = stringItem(t, si);
    if (item.rich) rich.add(texts.length);
    texts.push(item.text);
  }
  return new Strings(part, int(attr(t, t.root, "count")), texts, rich);
}
