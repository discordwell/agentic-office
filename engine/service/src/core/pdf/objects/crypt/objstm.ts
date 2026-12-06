// An object stream's members (ISO 32000-1 7.5.7), read by the core's own syntax reader from the stream's opened and
// decoded data. In an encrypted file pdf-lib never sees the stored bytes, and the members are plain as they stand:
// the stream was encrypted once as a whole.
import { decodeAlone } from "../library.ts";
import { Cursor, readValue } from "../syntax.ts";
import { numOf, type PdfValue } from "../value.ts";

/** Each member's value by object number; a member that does not parse is left out. */
export function objectStreamMembers(stream: PdfValue & { t: "stream" }): Map<number, PdfValue> {
  const out = new Map<number, PdfValue>();
  const data = decodeAlone(stream);
  if (!(data instanceof Uint8Array)) return out;
  const count = numOf(stream.v.dict.get("N")) ?? 0;
  const first = numOf(stream.v.dict.get("First")) ?? 0;
  const c = new Cursor(data, 0);
  const pairs: [number, number][] = [];
  for (let i = 0; i < count; i++) {
    const num = c.integer();
    const offset = c.integer();
    if (num === null || offset === null) break;
    pairs.push([num, offset]);
  }
  for (const [num, offset] of pairs) {
    try {
      if (!out.has(num)) out.set(num, readValue(new Cursor(data, first + offset)));
    } catch {
      continue;
    }
  }
  return out;
}
