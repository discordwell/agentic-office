// The prolog scan: what a part holds before its root element, read without tokenizing the part. A document type
// declaration can stand only there, so this scan refuses one at open while the tokenizer waits for first use.
import type { WorkMeter } from "./meter.ts";

function isSpace(c: number): boolean {
  return c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d;
}

/**
 * The offset of a document type declaration in the prolog, or -1. A prolog that is not well formed stops the scan;
 * the tokenizer refuses it when the part is first used.
 */
export function prologDoctype(text: string, meter?: WorkMeter): number {
  let p = 0;
  for (;;) {
    while (p < text.length && isSpace(text.charCodeAt(p))) p++;
    let close = -1;
    if (text.startsWith("<!DOCTYPE", p)) break;
    if (text.startsWith("<!--", p)) close = text.indexOf("-->", p + 4) + 3;
    else if (text.startsWith("<?", p)) close = text.indexOf("?>", p + 2) + 2;
    if (close < 3) {
      if (meter !== undefined) meter.units += p;
      return -1;
    }
    p = close;
  }
  if (meter !== undefined) meter.units += p;
  return p;
}
