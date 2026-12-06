// Small PDFs written by hand for the object layer's tests: each object's body is given as text, and the builder
// writes the header, the offsets and one cross-reference section of the asked form.
import { zlibSync } from "fflate";

export type BuildForm = "table" | "stream" | "hybrid";
export interface BuildObject {
  readonly num: number;
  readonly gen?: number;
  readonly body: string;
}

const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);

export function join(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** "n g obj" bodies at known offsets, from `start` on. */
function place(objects: readonly BuildObject[], start: number) {
  const offsets = new Map<number, { at: number; gen: number }>();
  const parts: Uint8Array[] = [];
  let at = start;
  for (const o of objects) {
    const bytes = latin1(`${o.num} ${o.gen ?? 0} obj\n${o.body}\nendobj\n`);
    offsets.set(o.num, { at, gen: o.gen ?? 0 });
    parts.push(bytes);
    at += bytes.length;
  }
  return { offsets, parts, at };
}

function table(
  offsets: ReadonlyMap<number, { at: number; gen: number }>,
  withZero: boolean,
): string {
  const nums = [...offsets.keys()].sort((a, b) => a - b);
  let text = "xref\n";
  if (withZero) text += "0 1\n0000000000 65535 f\r\n";
  for (const n of nums) {
    const e = offsets.get(n) ?? { at: 0, gen: 0 };
    text += `${n} 1\n${String(e.at).padStart(10, "0")} ${String(e.gen).padStart(5, "0")} n\r\n`;
  }
  return text;
}

/** An xref stream's data with PNG "up" prediction, the form most writers use. */
function streamData(rows: readonly (readonly [number, number, number])[]): Uint8Array {
  const width = 1 + 4 + 2;
  const plain = rows.map(([t, a, b]) => [
    t,
    (a >>> 24) & 255,
    (a >>> 16) & 255,
    (a >>> 8) & 255,
    a & 255,
    (b >> 8) & 255,
    b & 255,
  ]);
  const out: number[] = [];
  plain.forEach((row, r) => {
    out.push(2);
    for (let i = 0; i < width; i++)
      out.push(((row[i] ?? 0) - (r > 0 ? (plain[r - 1]?.[i] ?? 0) : 0)) & 255);
  });
  return zlibSync(Uint8Array.from(out));
}

/** A cross-reference stream object listing `rows` (type, field 2, field 3) for `nums`, numbered `own`. */
export function xrefStream(
  own: number,
  rows: ReadonlyMap<number, readonly [number, number, number]>,
  trailer: string,
): Uint8Array {
  const nums = [...rows.keys()].sort((a, b) => a - b);
  const data = streamData(nums.map((n) => rows.get(n) ?? [0, 0, 0]));
  const index = nums.map((n) => `${n} 1`).join(" ");
  const head = `${own} 0 obj\n<< /Type /XRef /W [1 4 2] /Index [${index}] /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns 7 >> /Length ${data.length} ${trailer} >>\nstream\n`;
  return join([latin1(head), data, latin1("\nendstream\nendobj\n")]);
}

/** A whole file of one revision. `trailer` is the trailer's keys other than /Size, such as "/Root 1 0 R". */
export function buildPdf(
  objects: readonly BuildObject[],
  trailer: string,
  form: BuildForm = "table",
): Uint8Array {
  const header = latin1("%PDF-1.7\n%\xe2\xe3\xcf\xd3\n");
  const { offsets, parts, at } = place(objects, header.length);
  const size = objects.reduce((m, o) => Math.max(m, o.num), 0) + 1;
  if (form === "table") {
    const tail = `${table(offsets, true)}trailer\n<< /Size ${size} ${trailer} >>\nstartxref\n${at}\n%%EOF\n`;
    return join([header, ...parts, latin1(tail)]);
  }
  const rows = new Map([...offsets].map(([n, e]) => [n, [1, e.at, e.gen] as const]));
  rows.set(size, [1, at, 0]);
  const stream = xrefStream(size, rows, `/Size ${size + 1} ${trailer}`);
  return join([header, ...parts, stream, latin1(`startxref\n${at}\n%%EOF\n`)]);
}

/** An update appended by hand, with the section's form and its trailer's keys other than /Size and /Prev. */
export function appendByHand(
  base: Uint8Array,
  objects: readonly BuildObject[],
  trailer: string,
  prev: number,
  size: number,
  form: "table" | "stream" = "table",
): Uint8Array {
  const { offsets, parts, at } = place(objects, base.length);
  if (form === "table") {
    const tail = `${table(offsets, true)}trailer\n<< /Size ${size} ${trailer} /Prev ${prev} >>\nstartxref\n${at}\n%%EOF\n`;
    return join([base, ...parts, latin1(tail)]);
  }
  const rows = new Map([...offsets].map(([n, e]) => [n, [1, e.at, e.gen] as const]));
  rows.set(size, [1, at, 0]);
  const stream = xrefStream(size, rows, `/Size ${size + 1} ${trailer} /Prev ${prev}`);
  return join([base, ...parts, stream, latin1(`startxref\n${at}\n%%EOF\n`)]);
}

/** The last startxref's value. */
export function lastStartxref(bytes: Uint8Array): number {
  const text = new TextDecoder("latin1").decode(bytes);
  const m = /startxref\s+(\d+)\s+%%EOF\s*$/u.exec(text);
  return Number(m?.[1] ?? -1);
}

/** A catalog, a page tree of one page, and a form whose text field `Name` holds `value`, as objects 1 to 5. */
export function formObjects(value: string): BuildObject[] {
  return [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>" },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>" },
    { num: 3, body: "<< /Type /Page /Parent 2 0 R /Annots [4 0 R] /Contents 6 0 R >>" },
    {
      num: 4,
      body: `<< /Type /Annot /Subtype /Widget /FT /Tx /T (Name) /V (${value}) /DA (/Helv 10 Tf 0 g) /Rect [50 700 250 720] /P 3 0 R /AP << /N 7 0 R >> >>`,
    },
    {
      num: 5,
      body: "<< /Fields [4 0 R] /DR << /Font << /Helv 8 0 R >> >> /DA (/Helv 0 Tf 0 g) >>",
    },
    { num: 6, body: streamBody("", "BT /F1 12 Tf (Hi) Tj ET") },
    {
      num: 7,
      body: streamBody(
        "/Type /XObject /Subtype /Form /BBox [0 0 200 20]",
        `/Tx BMC (${value}) Tj EMC`,
      ),
    },
    { num: 8, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
  ];
}

/** A stream object's body: its dictionary keys, /Length of `data`, and the data. */
export const streamBody = (keys: string, data: string): string =>
  `<< ${keys} /Length ${data.length} >>\nstream\n${data}\nendstream`;

const pad = (n: number): string => String(n).padStart(10, "0");

/**
 * A hybrid file: objects 4 and 5 sit in object stream 6, listed only by the cross-reference stream 7 that the
 * table's trailer names in /XRefStm; the table lists them as free, as hybrid writers do.
 */
export function buildHybrid(): Uint8Array {
  const header = latin1("%PDF-1.5\n%\xe2\xe3\xcf\xd3\n");
  const inner = ["<< /Type /Annot /Subtype /Text /Contents (packed) >>", "(second)"];
  const first = `4 0 5 ${inner[0]?.length ?? 0} `;
  const plain: BuildObject[] = [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /Extra 4 0 R >>" },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Annots [4 0 R] >>" },
    {
      num: 6,
      body: streamBody(`/Type /ObjStm /N 2 /First ${first.length}`, `${first}${inner.join("")}`),
    },
  ];
  const { offsets, parts, at } = place(plain, header.length);
  const rows = new Map<number, readonly [number, number, number]>([
    [4, [2, 6, 0]],
    [5, [2, 6, 1]],
    [7, [1, at, 0]],
  ]);
  const stm = xrefStream(7, rows, "/Size 8");
  let text = "xref\n0 8\n0000000000 65535 f\r\n";
  for (let n = 1; n < 8; n++) {
    const e = offsets.get(n);
    text += e === undefined ? "0000000000 00000 f\r\n" : `${pad(e.at)} 00000 n\r\n`;
  }
  const tableAt = at + stm.length;
  const tail = `${text}trailer\n<< /Size 8 /Root 1 0 R /XRefStm ${at} >>\nstartxref\n${tableAt}\n%%EOF\n`;
  return join([header, ...parts, stm, latin1(tail)]);
}

/**
 * A linearized original: the linearization dictionary first, the first-page section after it, whose trailer is
 * followed by "startxref 0" or, when `namesSelf`, by its own offset; then the main section at the end, which the
 * first-page trailer's /Prev names and the last startxref names in turn.
 */
export function buildLinearized(namesSelf: boolean): Uint8Array {
  let length = 0;
  for (;;) {
    const bytes = linearizedOnce(length, namesSelf);
    if (bytes.length === length) return bytes;
    length = bytes.length;
  }
}

function linearizedOnce(length: number, namesSelf: boolean): Uint8Array {
  const header = latin1("%PDF-1.7\n%\xe2\xe3\xcf\xd3\n");
  const lin = latin1(
    `1 0 obj\n<< /Linearized 1 /L ${pad(length)} /O 4 /E 0 /N 1 /T 0 /H [0 0] >>\nendobj\n`,
  );
  const firstAt = header.length + lin.length;
  const firstPage = (pageAt: number, mainAt: number): string =>
    `xref\n1 1\n${pad(header.length)} 00000 n\r\n4 1\n${pad(pageAt)} 00000 n\r\ntrailer\n` +
    `<< /Size 5 /Root 2 0 R /Prev ${pad(mainAt)} >>\nstartxref\n${namesSelf ? firstAt : 0}\n%%EOF\n`;
  const rest = place(
    [
      { num: 4, body: "<< /Type /Page /Parent 3 0 R /MediaBox [0 0 612 792] >>" },
      { num: 2, body: "<< /Type /Catalog /Pages 3 0 R >>" },
      { num: 3, body: "<< /Type /Pages /Kids [4 0 R] /Count 1 >>" },
    ],
    firstAt + firstPage(0, 0).length,
  );
  const fp = latin1(firstPage(rest.offsets.get(4)?.at ?? 0, rest.at));
  const main =
    `xref\n0 4\n0000000000 65535 f\r\n0000000000 00000 f\r\n${pad(rest.offsets.get(2)?.at ?? 0)} 00000 n\r\n` +
    `${pad(rest.offsets.get(3)?.at ?? 0)} 00000 n\r\ntrailer\n<< /Size 5 >>\nstartxref\n${firstAt}\n%%EOF\n`;
  return join([header, lin, fp, ...rest.parts, latin1(main)]);
}
