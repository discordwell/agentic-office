// A small PDF for ao's tests, written from its objects' bodies: object n is the n-th body, the first is the catalog,
// and a cross-reference table points at each. A stream body is `stream(keys, data)`.

/** A stream object's body: its dictionary keys, /Length of `data`, and the data. */
export const stream = (keys: string, data: string): string =>
  `<< ${keys} /Length ${data.length} >>\nstream\n${data}\nendstream`;

export function pdfBytes(bodies: readonly string[]): Uint8Array {
  let text = "%PDF-1.7\n%\xe2\xe3\xcf\xd3\n";
  const offsets: number[] = [];
  bodies.forEach((body, i) => {
    offsets.push(text.length);
    text += `${i + 1} 0 obj\n${body}\nendobj\n`;
  });
  const at = text.length;
  const rows = offsets.map((o) => `${String(o).padStart(10, "0")} 00000 n\r\n`).join("");
  text += `xref\n0 ${bodies.length + 1}\n0000000000 65535 f\r\n${rows}`;
  text += `trailer\n<< /Size ${bodies.length + 1} /Root 1 0 R >>\nstartxref\n${at}\n%%EOF\n`;
  return Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);
}

/**
 * A PDF of `pages` A4 pages that all draw one content stream of `shapes` small filled triangles in many colours: a
 * page takes PDFium a second or more to draw, while the file stays small.
 */
export function heavyPdf(pages: number, shapes: number): Uint8Array {
  const ops: string[] = [];
  for (let k = 0; k < shapes; k++) {
    const [x, y] = [(k * 37) % 590, (k * 53) % 830];
    const rgb = `${(k % 7) / 7} ${(k % 5) / 5} ${(k % 3) / 3} rg`;
    ops.push(`${rgb} ${x} ${y} m ${x + 9} ${y + 1} l ${x + 4} ${y + 8} l f`);
  }
  const kids = Array.from({ length: pages }, (_, i) => `${3 + i} 0 R`).join(" ");
  const page = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents ${3 + pages} 0 R >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${kids}] /Count ${pages} >>`,
    ...Array.from({ length: pages }, () => page),
    stream("", ops.join("\n")),
  ]);
}
