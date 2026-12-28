// Shared strings (ECMA-376 Part 1) and the text of an inline string. A string item's value is its own <t> and the <t>
// of each <r> run; a phonetic run (<rPh>) is reading aid, not value, and stays only in the bytes. ST_Xstring's _xHHHH_
// escapes are decoded, so _x000D_ reads as a carriage return and _x005F_ as an underscore.
import type { PartName } from "@agentic-office/types";
import { childElements, elementRange, localName, tagName, textContent } from "../xml/access.ts";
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

/** The value of an <si> or <is>, and whether a run of it carries its own font. `is`: whether an element is one of these. */
export function stringItem(
  t: XmlTokens,
  i: number,
  is: (el: number, local: string) => boolean = (el, local) => isEl(t, el, local),
): { readonly text: string; readonly rich: boolean } {
  let text = "";
  let rich = false;
  for (const c of childElements(t, i)) {
    if (is(c, "t")) text += textContent(t, c);
    else if (is(c, "r"))
      for (const x of childElements(t, c)) {
        if (is(x, "t")) text += textContent(t, x);
        else if (is(x, "rPr")) rich = true;
      }
  }
  return { text: decodeXstring(text), rich };
}

function sourceOf(t: XmlTokens, el: number): string {
  const { from, to } = elementRange(t, el);
  return t.source.slice(from, to);
}

class Strings implements SharedStrings {
  readonly part: PartName | null;
  readonly count: number | null;
  readonly unique: number;
  readonly #texts: readonly string[];
  readonly #rich: ReadonlyMap<number, string>;
  #index: Map<string, number> | null = null;

  constructor(part: PartName | null, count: number | null, texts: string[], rich: Map<number, string>) {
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

  runs(i: number): string | undefined {
    return this.#rich.get(i);
  }
}

export const NO_STRINGS: SharedStrings = new Strings(null, null, [], new Map());

export function readSharedStrings(t: XmlTokens, part: PartName): SharedStrings | string {
  if (!isEl(t, t.root, "sst"))
    return `${part}: the root is <${localName(tagName(t, t.root))}>, not <sst>`;
  const texts: string[] = [];
  const rich = new Map<number, string>();
  for (const si of kids(t, t.root, "si")) {
    const item = stringItem(t, si);
    if (item.rich) rich.set(texts.length, sourceOf(t, si));
    texts.push(item.text);
  }
  return new Strings(part, int(attr(t, t.root, "count")), texts, rich);
}
