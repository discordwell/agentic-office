// The text a marked-content sequence says its letters stand for, /ActualText, which a reader's search and copy take in
// place of the letters: taken off where the letters change, so no reader finds the old words there.
import { placedTokens } from "../fill/decode.ts";
import { dictOf, type ObjectDoc } from "../objects/index.ts";
import type { Mark } from "../content/walk.ts";
import { at } from "../read/index.ts";
import { nameWritten } from "./rewrite.ts";
import type { Splice } from "./write.ts";

/** The property list a BDC names in its resources, or null when its properties stand in the content. */
const listed = (m: Mark): string | null => {
  const [, props] = m.operands;
  return m.operands.length === 2 && props?.t === "name" ? props.v : null;
};

/** The mark written without the text it says; null where it says none. `data`: the content it is in. */
export function unsaid(doc: ObjectDoc, m: Mark, data: Uint8Array): Splice | null {
  if (m.op !== "BDC") return null;
  const name = listed(m);
  const text = (from: number, to: number): string => new TextDecoder("latin1").decode(data.subarray(from, to));
  const of = { in: m.in, at: m.at, end: m.end };
  if (name === null) {
    const tokens = placedTokens(data.subarray(m.at, m.end));
    const k = tokens.findIndex((t) => t.token.t === "name" && t.token.v === "ActualText");
    const [key, value] = [tokens[k], tokens[k + 1]];
    // The key's name starts at its slash.
    return key === undefined || value === undefined
      ? null
      : { ...of, text: `${text(m.at, m.at + key.at)}${text(m.at + value.end, m.end)}` };
  }
  const list = at(doc, at(doc, m.resources, "Properties"), name);
  if (dictOf(list)?.has("ActualText") !== true) return null;
  const tag = m.operands[0]?.t === "name" ? nameWritten(m.operands[0].v) : "/Span";
  const id = at(doc, list, "MCID");
  return { ...of, text: id?.t === "num" ? `${tag} <</MCID ${id.v}>> BDC` : `${tag} BMC`, unnamed: name };
}
