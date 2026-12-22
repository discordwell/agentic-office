// The number of a new caption: a copy of the SEQ field of one with the same label before it, so "Table 3" counts with
// the tables where the document has a "Figure 3" too, and one more than any the document shows can be typed. The
// chapter's number in "Figure 2-1" is a copy of such a caption's STYLEREF field in the same way.
import { captionNumber } from "@agentic-office/contracts/marks";
import type { Piece, Story, WBlock, WPara } from "../wml/index.ts";
import { fieldName } from "../wml/index.ts";
import { copyOf, type Field } from "./field-copy.ts";
import { shown } from "./ref-written.ts";

/** The chapter's number and the sign behind it before a caption's own, "2-", as a field's token or as it shows. */
const CHAPTER = /(?:⟦field STYLEREF[^⟦⟧]*⟧|(?<=[ \u00a0])(?:\d+|\p{Lu})(?:[.-]\d+)*)[-–—.:]$/u;
/** The word before a number, in small letters; "" for none. */
const labelOf = (before: string): string =>
  (/(\p{L}[\p{L}\p{M}.]*)[ \u00a0]$/u.exec(before.replace(CHAPTER, ""))?.[1] ?? "").toLowerCase();
/** The fields that number a caption. */
const NUMBERS: ReadonlySet<string> = new Set(["SEQ", "STYLEREF"]);

function* parasIn(blocks: readonly WBlock[]): Generator<WPara> {
  for (const b of blocks) {
    if (b.k === "p") yield b;
    else if (b.k === "sdt") yield* parasIn(b.blocks);
    else for (const row of b.rows) for (const cell of row.cells) yield* parasIn(cell.blocks);
  }
}

/** The fields that number a caption right in a paragraph, each with the word before it. */
const captionsOf = (pieces: readonly Piece[]): { readonly f: Field; readonly label: string }[] =>
  pieces.flatMap((f, k) =>
    f.k === "field" && NUMBERS.has(fieldName(f.instr)) ? [{ f, label: labelOf(shown(pieces.slice(0, k))) }] : [],
  );

/** A copied field's markup with `text` for its result. */
function showing(xml: string, text: string): string {
  let put = false;
  return xml.replace(/<((?:[\w.-]+:)?)t(\s[^>]*)?>[^<]*<\/\1t>/gu, (_, prefix: string, attrs: string | undefined) => {
    const words = put ? "" : text;
    put = true;
    return `<${prefix}t${attrs ?? ""}>${words}</${prefix}t>`;
  });
}

/**
 * The markup of the field that `token`, "⟦field SEQ: "4"⟧", names in one of `texts`, its number a figure or letters;
 * null where the word before it is the label of no caption whose field can be copied.
 */
export function captionCopy(story: Story, token: string, texts: readonly string[]): string | null {
  const { field = "", shown: typed } = captionNumber(token) ?? {};
  const text = texts.find((t) => t.includes(token));
  if (typed === undefined || text === undefined || !/^[\p{L}\d][\p{L}\d.-]*$/u.test(typed)) return null;
  const label = labelOf(text.slice(0, text.indexOf(token)));
  if (label === "") return null;
  for (const p of parasIn(story.blocks))
    for (const c of captionsOf(p.pieces)) {
      const same = c.label === label && field.split(" ")[0] === fieldName(c.f.instr);
      const xml = same ? copyOf(story.named, c.f) : null;
      if (xml !== null) return showing(xml, typed);
    }
  return null;
}
