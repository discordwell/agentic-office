// The bytes of an XML part and its text. Decoding is strict, so a part the core rewrites is encoded back to
// exactly the bytes it came from, byte order mark included. UTF-8 goes through the platform's decoder in its fatal
// mode, which refuses bad bytes where its default mode would replace them with U+FFFD and rewrite a part silently.
import type { WorkMeter } from "./meter.ts";

export interface XmlEncoding {
  readonly form: "utf-8" | "utf-16le" | "utf-16be";
  readonly bom: boolean;
}
export type DecodeResult =
  | { readonly ok: true; readonly text: string; readonly encoding: XmlEncoding }
  | { readonly ok: false; readonly detail: string };

export const UTF8: XmlEncoding = { form: "utf-8", bom: false };

const FLUSH = 8192;

class UnitBuffer {
  private readonly units = new Uint16Array(FLUSH + 2);
  private n = 0;
  private readonly parts: string[] = [];
  push(u: number): void {
    this.units[this.n++] = u;
    if (this.n >= FLUSH) this.flush();
  }
  flush(): void {
    if (this.n === 0) return;
    this.parts.push(String.fromCharCode(...this.units.subarray(0, this.n)));
    this.n = 0;
  }
  text(): string {
    this.flush();
    return this.parts.join("");
  }
}

// Fatal: no overlong form, no surrogate, nothing above U+10FFFF, no cut sequence (WHATWG Encoding's UTF-8 decoder).
// ignoreBOM keeps a U+FEFF the text holds; a part's own byte order mark is skipped by the caller.
const STRICT = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
const ENCODER = new TextEncoder();

/** Strict UTF-8: no overlong form, no surrogate, nothing above U+10FFFF, no cut sequence. Null when invalid. */
export function decodeUtf8(bytes: Uint8Array, from = 0, meter?: WorkMeter): string | null {
  let text: string;
  try {
    text = STRICT.decode(from === 0 ? bytes : bytes.subarray(from));
  } catch {
    return null;
  }
  if (meter !== undefined) meter.units += bytes.length - from;
  return text;
}

/** UTF-8 bytes of a string. A lone surrogate, which no well-formed part holds, is written as U+FFFD. */
export function encodeUtf8(text: string): Uint8Array {
  return ENCODER.encode(text);
}

function decodeUtf16(bytes: Uint8Array, little: boolean): string | null {
  if ((bytes.length - 2) % 2 !== 0) return null;
  const out = new UnitBuffer();
  for (let i = 2; i < bytes.length; i += 2) {
    const a = bytes[i]!;
    const b = bytes[i + 1]!;
    out.push(little ? a | (b << 8) : (a << 8) | b);
  }
  return out.text();
}

function encodeUtf16(text: string, little: boolean): Uint8Array {
  const out = new Uint8Array(2 + text.length * 2);
  out[0] = little ? 0xff : 0xfe;
  out[1] = little ? 0xfe : 0xff;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    out[2 + i * 2] = little ? c & 0xff : c >> 8;
    out[3 + i * 2] = little ? c >> 8 : c & 0xff;
  }
  return out;
}

const DECLARED =
  /^<\?xml[\x20\t\r\n]+version[\x20\t\r\n]*=[\x20\t\r\n]*(?:"[^"]*"|'[^']*')[\x20\t\r\n]+encoding[\x20\t\r\n]*=[\x20\t\r\n]*(?:"([A-Za-z][\w.-]*)"|'([A-Za-z][\w.-]*)')/;
// Encodings that agree with UTF-8 on ASCII. A part that names one and holds only ASCII reads the same either way.
const ASCII_SUPERSETS = new Set(["us-ascii", "ascii", "iso-8859-1", "latin1", "windows-1252"]);

/** The text of an XML part, and how to write it back. UTF-16 needs its byte order mark (XML 1.0 4.3.3). */
export function decodeXmlBytes(bytes: Uint8Array, meter?: WorkMeter): DecodeResult {
  let encoding: XmlEncoding;
  let text: string | null;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    encoding = { form: "utf-8", bom: true };
    text = decodeUtf8(bytes, 3, meter);
  } else if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    encoding = { form: "utf-16le", bom: true };
    text = decodeUtf16(bytes, true);
  } else if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    encoding = { form: "utf-16be", bom: true };
    text = decodeUtf16(bytes, false);
  } else if ((bytes[0] === 0x3c && bytes[1] === 0) || (bytes[0] === 0 && bytes[1] === 0x3c)) {
    return { ok: false, detail: "UTF-16 without a byte order mark" };
  } else {
    encoding = UTF8;
    text = decodeUtf8(bytes, 0, meter);
  }
  if (text === null) return { ok: false, detail: `bytes that are not ${encoding.form}` };
  if (meter !== undefined && encoding.form !== "utf-8") meter.units += bytes.length;
  const m = DECLARED.exec(text.slice(0, 200));
  const declared = (m?.[1] ?? m?.[2])?.toLowerCase();
  if (declared !== undefined) {
    const utf16 = encoding.form !== "utf-8";
    const agrees = utf16
      ? declared.startsWith("utf-16")
      : declared === "utf-8" ||
        declared === "utf8" ||
        (ASCII_SUPERSETS.has(declared) && bytes.every((b) => b < 0x80));
    if (!agrees)
      return { ok: false, detail: `declares encoding ${declared} but is ${encoding.form}` };
  }
  return { ok: true, text, encoding };
}

export function encodeXmlText(text: string, encoding: XmlEncoding): Uint8Array {
  if (encoding.form === "utf-16le") return encodeUtf16(text, true);
  if (encoding.form === "utf-16be") return encodeUtf16(text, false);
  const body = encodeUtf8(text);
  if (!encoding.bom) return body;
  const out = new Uint8Array(body.length + 3);
  out.set([0xef, 0xbb, 0xbf]);
  out.set(body, 3);
  return out;
}
