// What a script's source leaves in the words of a Word file: Markdown's marks, "**Bring a rope**" or "## Fees", the
// codes of a program, "Pier A\nPier B" or "Larch &amp; Lowe", and its word for no value, "nan", in a table's cell. A
// text that is about such marks, or sets them as code, means them; "None" and "**" beside a figure are a writer's own.
import type { OpenDocument } from "@agentic-office/contracts";
import { wordRead, type TextPara } from "./word-read.ts";

export type MarkupKind = "markdown" | "codes" | "empty";
export interface Markup {
  readonly kind: MarkupKind;
  /** The words that show it. */
  readonly words: string;
}

const MARKDOWN = [
  /(?<![*\p{L}\p{N}])\*\*(?=[^\s*])[^*]{1,120}?(?<=[^\s*])\*\*(?![*\p{L}\p{N}])/gu,
  /(?<![_\p{L}\p{N}])__(?=[^\s_])[^_]{1,120}?(?<=[^\s_])__(?![_\p{L}\p{N}])/gu,
  /^#{2,6} (?=\p{L}|\d).{1,120}/gu,
  /^\|?(?:\s*:?-{3,}:?\s*\|)+(?:\s*:?-{3,}:?\s*)?$/gu,
  /^```.*/gu,
  /(?<!!)\[[^\]]{1,80}\]\(https?:\/\/[^)\s]+\)/gu,
];
const CODES = [
  /[^\s\\]*[\p{L}\p{N}.,;)]\\n(?=[\p{Lu}\p{N}•*-])[^\s\\]*/gu,
  /\S*&(?:amp|lt|gt|nbsp|quot|apos|ndash|mdash|#\d{2,5}|#x[0-9a-f]{2,5});\S*/giu,
  /\S*\\u[0-9a-f]{4}\S*/giu,
  /\S*<br\s?\/?>\S*|<(b|i|u|strong|em|p|li)>[^<>]{1,120}<\/\1>/gu,
  /\[object Object\]/gu,
];
const NO_VALUE = /^(?:nan|NaN|NaT|undefined|null)$/u;
/** A path, whose parts begin with a backslash. */
const PATH = /\p{L}:\\|\\\\/u;
/** What the text is about where it shows such marks on purpose. */
const ABOUT = /\b(?:markdown|html|xml|json|javascript|python|regex|latex|source code|escape sequences?)\b/iu;
const CODE_STYLE = /code|html|verbatim|source|listing|preformat/iu;
const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;

/** Whether a paragraph is set as code, by its style or by the face of any of its letters. */
const isCode = (p: TextPara): boolean =>
  CODE_STYLE.test(p.body?.style ?? "") || p.para.pieces.some((x) => x.k === "text" && CODE_FACE.test(x.props.font ?? ""));

const shown = (p: TextPara, all: readonly RegExp[]): string[] => all.flatMap((re) => [...p.said.matchAll(re)].map((m) => m[0].trim()));

/** Every such mark of the text, in reading order; none in a text about them. */
export function markupIn(doc: OpenDocument): Markup[] {
  const { paras } = wordRead(doc);
  if (paras.some((p) => ABOUT.test(p.said))) return [];
  return paras.flatMap((p): Markup[] => {
    if (isCode(p)) return [];
    const codes = PATH.test(p.said) ? [] : shown(p, CODES);
    return [
      ...shown(p, MARKDOWN).map((words) => ({ kind: "markdown" as const, words })),
      ...codes.map((words) => ({ kind: "codes" as const, words })),
      ...(p.cell && NO_VALUE.test(p.said) ? [{ kind: "empty" as const, words: p.said }] : []),
    ];
  });
}
