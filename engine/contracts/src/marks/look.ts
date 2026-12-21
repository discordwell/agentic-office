// A hand-set face in the folder's words: "Times New Roman 12 pt", "colour FF0000", "highlight yellow", joined by "
// · " in a line's [ ] and in a span's braces, [words]{colour FF0000}. Read and written here alone. The language a
// run's Latin text is checked in is one of its words too: "lang es-ES".
import { HIGHLIGHTS } from "@agentic-office/types";
import type { RunLook } from "../projection.ts";
import { gutterOf, isParaLookWord, tableWidthOf, widthsOf } from "./para-look.ts";
import { heightOf } from "./row-height.ts";

const FACE = /^(.+\S) (\d+(?:\.\d+)?) pt$/u;
const SIZE = /^(\d+(?:\.\d+)?) pt$/u;
const FONT = /^font (.+\S)$/u;
const INK = /^colou?r (auto|[0-9A-Fa-f]{6})$/u;
const MARKER = /^highlight (\S+)$/u;
/** A language tag as Word writes one in w:lang: "es-ES", "x-none". */
export const LANGUAGE_TAG: RegExp = /^[A-Za-z]{1,8}(?:-[A-Za-z0-9]{1,8})*$/u;
const LANG = /^lang (\S+)$/u;
const MARKERS = new Map<string, string>(
  [...HIGHLIGHTS, "none"].map((h) => [h.toLowerCase(), h] as const),
);

/** One face word read into `out`, or false when it is none. */
export function faceWord(
  item: string,
  out: { -readonly [K in keyof RunLook]: RunLook[K] },
): boolean {
  // "indent 18 pt" reads as a font and a size: an indent word is no face word, nor a table's width, widths, gutter or
  // its rows' height.
  if (
    isParaLookWord(item) ||
    heightOf(item, "rows") !== null ||
    widthsOf(item) !== null ||
    tableWidthOf(item) !== null ||
    gutterOf(item) !== null
  )
    return false;
  const face = FACE.exec(item);
  if (face !== null) {
    out.font = face[1] ?? "";
    out.size = Number(face[2]);
    return true;
  }
  const size = SIZE.exec(item);
  if (size !== null) out.size = Number(size[1]);
  const font = FONT.exec(item);
  if (font !== null) out.font = font[1] ?? "";
  const ink = (INK.exec(item)?.[1] ?? "").toUpperCase();
  if (ink !== "") out.color = ink === "AUTO" ? "auto" : ink;
  const marker = MARKERS.get((MARKER.exec(item)?.[1] ?? "").toLowerCase());
  if (marker !== undefined) out.highlight = marker;
  const lang = LANG.exec(item)?.[1];
  const tagged = lang !== undefined && LANGUAGE_TAG.test(lang);
  if (tagged) out.lang = lang;
  return size !== null || font !== null || ink !== "" || marker !== undefined || tagged;
}

/** True when an item of a line's [ ] is a face word. */
export const isFaceWord = (item: string): boolean => faceWord(item, {});

/** True when an item of a line's [ ] names a language. */
export const isLangWord = (item: string): boolean => /^lang /u.test(item) && isFaceWord(item);

/** A word that starts as a language does and names no language tag: read as nothing, it would set no language. */
export const unreadLangWord = (word: string): boolean => /^lang\b/u.test(word) && !isFaceWord(word);

/** How a language is written, from the words the reader takes. */
export const LANG_FORM = "a language as lang es-ES, its language tag";

/** A span's words read as a face, or null when one of them is no face word. */
export function readFace(words: string): RunLook | null {
  const out: { -readonly [K in keyof RunLook]: RunLook[K] } = {};
  const items = words.split("·").map((w) => w.trim());
  return items.every((w) => faceWord(w, out)) ? out : null;
}

/**
 * A face as its words, in a fixed order. The font goes with a size, so `fill` gives the one missing: its styles'
 * value, which a reader takes back as no change.
 */
export function faceWords(look: RunLook, fill: RunLook = {}): string[] {
  const out: string[] = [];
  const font = look.font ?? (look.size === undefined ? undefined : fill.font);
  const size = look.size ?? (look.font === undefined ? undefined : fill.size);
  if (font !== undefined && size !== undefined) out.push(`${font} ${String(size)} pt`);
  else if (size !== undefined) out.push(`${String(size)} pt`);
  else if (font !== undefined) out.push(`font ${font}`);
  if (look.color !== undefined) out.push(`colour ${look.color}`);
  if (look.highlight !== undefined) out.push(`highlight ${look.highlight}`);
  if (look.lang !== undefined) out.push(`lang ${look.lang}`);
  return out;
}

/** One key per face: two faces with one key show alike. */
export const faceKey = (look: RunLook | null | undefined): string =>
  look === null || look === undefined
    ? ""
    : [look.font?.toLowerCase(), look.size, look.color, look.highlight, look.lang?.toLowerCase()].join(
        "|",
      );
