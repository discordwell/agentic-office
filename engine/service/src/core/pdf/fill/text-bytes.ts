// A text string as a value, a note's text or a name is written into the file. Anything past ASCII goes as UTF-16BE,
// which every reader decodes alike: qpdf takes a PDFDocEncoding string with over a fifth of its bytes above 126 for
// binary, so its JSON gives "3º" (<33BA>) as no text at all.
const PLAIN = /^[\t\n\r\x20-\x7e]*$/u;

/** A text string's bytes: ASCII when every character is printable ASCII, a tab or a line break, else UTF-16BE. */
export function textBytes(text: string): Uint8Array {
  if (PLAIN.test(text)) return Uint8Array.from(text, (c) => c.charCodeAt(0));
  const out = [0xfe, 0xff];
  for (let i = 0; i < text.length; i++) {
    const u = text.charCodeAt(i);
    out.push(u >> 8, u & 0xff);
  }
  return Uint8Array.from(out);
}
