// The state folder's files as they stand on disk: in bytes no word of a document has, so a search and replace run over
// the whole folder finds nothing in them and leaves them as they are. The state records what each line read when the
// folder was laid out; replaced along with the line, it would say that nothing changed, and the edit would be lost.
// Seven bits a byte, the eighth always set: words in ASCII never match there. A newline that a line editor put at the
// end is passed over, and gzip's own checksum tells a text that was changed all the same.
import { gunzipSync, gzipSync } from "node:zlib";

const HIGH = 0x80;

export function sealed(bytes: Uint8Array): Uint8Array {
  const out = new Uint8Array(Math.ceil((bytes.length * 8) / 7));
  let [held, bits, at] = [0, 0, 0];
  for (const b of bytes) {
    held = ((held << 8) | b) & 0x7fff;
    bits += 8;
    while (bits >= 7) {
      bits -= 7;
      out[at++] = HIGH | ((held >> bits) & 0x7f);
    }
  }
  if (bits > 0) out[at] = HIGH | ((held << (7 - bits)) & 0x7f);
  return out;
}

export function unsealed(bytes: Uint8Array): Uint8Array {
  const own = bytes.at(-1) === 0x0a ? bytes.subarray(0, -1) : bytes;
  const out = new Uint8Array(Math.floor((own.length * 7) / 8));
  let [held, bits, at] = [0, 0, 0];
  for (const b of own) {
    held = ((held << 7) | (b & 0x7f)) & 0x7fff;
    bits += 7;
    if (bits < 8) continue;
    bits -= 8;
    out[at++] = (held >> bits) & 0xff;
  }
  return out;
}

export const sealedText = (text: string): Uint8Array => sealed(gzipSync(text));

/** The text of a state file; one an older ao wrote stands there as it is. Throws where its bytes were changed. */
export function unsealedText(bytes: Uint8Array): string {
  return (bytes[0] ?? 0) < HIGH
    ? new TextDecoder().decode(bytes)
    : gunzipSync(unsealed(bytes)).toString("utf8");
}
