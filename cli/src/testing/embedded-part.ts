// A part of a font a PDF embeds for letters of two bytes, as the file's own objects say it. Test code only.
import { readFileSync } from "node:fs";
import { fontFrom } from "@agentic-office/service/core/pdf/fill";
import { arrayOf, dictOf, nameOf, numOf, openObjects, refOf } from "@agentic-office/service/core/pdf/objects";
import { at, resolve } from "@agentic-office/service/core/pdf/read";

/** A font a file embeds for letters of two bytes, as its objects say: what each code draws, how wide, and as which text. */
export interface EmbeddedPart {
  readonly encoding: string | null;
  readonly glyphs: string | null;
  readonly codes: number;
  readonly widths: readonly number[];
  /** The text its map gives the codes 1, 2 and on. */
  readonly text: string;
  /** The font file itself, a part of the font. */
  readonly program: Uint8Array;
}

export async function partOf(file: string, name: string): Promise<EmbeddedPart> {
  const r = await openObjects(new Uint8Array(readFileSync(file)));
  if (!r.ok) throw new Error(`${file} does not open`);
  const { doc } = r;
  for (const ref of doc.refs()) {
    const v = doc.get(ref);
    if (nameOf(at(doc, v, "Subtype")) !== "Type0" || !(nameOf(at(doc, v, "BaseFont")) ?? "").endsWith(`+${name}`)) continue;
    const own = resolve(doc, (arrayOf(at(doc, v, "DescendantFonts")) ?? [])[0]);
    const holder = dictOf(at(doc, own, "FontDescriptor"));
    const program = refOf(holder?.get("FontFile2") ?? holder?.get("FontFile3"));
    const data = program === null ? null : doc.decoded(program);
    const widths = arrayOf(resolve(doc, (arrayOf(at(doc, own, "W")) ?? [])[1])) ?? [];
    return {
      encoding: nameOf(at(doc, v, "Encoding")),
      glyphs: nameOf(at(doc, own, "CIDToGIDMap")),
      codes: widths.length,
      widths: widths.map((w) => numOf(w) ?? 0),
      text: widths.map((_, k) => fontFrom(doc, "F", v)?.char(k + 1) ?? "?").join(""),
      program: data instanceof Uint8Array ? data : new Uint8Array(),
    };
  }
  throw new Error(`${file} embeds no part of ${name}`);
}
