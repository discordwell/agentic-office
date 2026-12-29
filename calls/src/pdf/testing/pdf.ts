// A small PDF for the tests of the calls, from what stands on its pages. Every object is written in plain text, and
// places are given from a page's top left corner, as the calls give them.

export interface Text {
  readonly at: readonly [number, number];
  readonly words: string;
  readonly size?: number;
}
/** An annotation's keys, its /Rect made of `box`; `{m0}` in them stands for the file's first annotation, and so on. */
export interface Annot {
  readonly box: readonly [number, number, number, number];
  readonly keys: string;
  /** What its look draws, in a form as large as its box. */
  readonly look?: string;
}
export interface Page {
  readonly text?: readonly Text[];
  /** Operators drawn before the text. */
  readonly drawn?: string;
  /** Fields and marks. A field's keys have its /T. */
  readonly on?: readonly Annot[];
  /** More keys of the page: "/Rotate 90". */
  readonly keys?: string;
}

const HEIGHT = 842;
export const WIDTH = 595;
const HEAD = 6;

export const stream = (keys: string, data: string): string => `<< ${keys} /Length ${data.length} >>\nstream\n${data}\nendstream`;
const escaped = (words: string): string => words.replace(/[\\()]/gu, "\\$&");

/** Objects by number, a cross-reference table over them, and the trailer. */
function written(bodies: readonly string[]): Uint8Array {
  let text = "%PDF-1.7\n%\xe2\xe3\xcf\xd3\n";
  const rows = bodies.map((body, i) => {
    const at = text.length;
    text += `${i + 1} 0 obj\n${body}\nendobj\n`;
    return `${String(at).padStart(10, "0")} 00000 n\r\n`;
  });
  const at = text.length;
  text += `xref\n0 ${bodies.length + 1}\n0000000000 65535 f\r\n${rows.join("")}trailer\n<< /Size ${bodies.length + 1} /Root 1 0 R /Info 5 0 R >>\nstartxref\n${at}\n%%EOF\n`;
  return Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);
}

/** An A4 file of these pages. `catalog`: more keys of the catalog; `info`: more properties; `objects`: more objects, `{o0}` in any keys the first. */
export function pdf(pages: readonly Page[], { catalog = "", info = "", objects = [] }: { readonly catalog?: string; readonly info?: string; readonly objects?: readonly string[] } = {}): Uint8Array {
  const annots = pages.flatMap((p, page) => (p.on ?? []).map((a) => ({ ...a, page })));
  const pageAt = (i: number): number => HEAD + 2 * i;
  const annotAt = (k: number): number => pageAt(pages.length) + 2 * k;
  const objectAt = (k: number): number => annotAt(annots.length) + k;
  const named = (keys: string): string =>
    keys
      .replace(/\{p(\d+)\}/gu, (_, n: string) => `${pageAt(Number(n))} 0 R`)
      .replace(/\{m(\d+)\}/gu, (_, n: string) => `${annotAt(Number(n))} 0 R`)
      .replace(/\{o(\d+)\}/gu, (_, n: string) => `${objectAt(Number(n))} 0 R`);
  const refs = (of: (a: (typeof annots)[number]) => boolean): string => annots.flatMap((a, k) => (of(a) ? [`${annotAt(k)} 0 R`] : [])).join(" ");
  const fields = refs((a) => a.keys.includes("/T ") && a.keys.includes("/FT"));
  const form = fields === "" || catalog.includes("/AcroForm") ? "" : `/AcroForm << /Fields [${fields}] /CO [${refs((a) => a.keys.includes("/AA << /C"))}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R /ZaDb 4 0 R >> >> >>`;
  const content = (p: Page): string =>
    [p.drawn ?? "", ...(p.text ?? []).map((t) => `BT /F1 ${t.size ?? 11} Tf ${t.at[0]} ${HEIGHT - t.at[1]} Td (${escaped(t.words)}) Tj ET`)].join("\n");
  return written([
    `<< /Type /Catalog /Pages 2 0 R ${form} ${named(catalog)} >>`,
    `<< /Type /Pages /Count ${pages.length} /Kids [${pages.map((_, i) => `${pageAt(i)} 0 R`).join(" ")}] /MediaBox [0 0 ${WIDTH} ${HEIGHT}] /Resources << /Font << /F1 3 0 R >> >> >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>",
    `<< /Title (Mooring) /Author (Ann Teal) ${info} >>`,
    ...pages.flatMap((p, i) => [
      `<< /Type /Page /Parent 2 0 R /Contents ${pageAt(i) + 1} 0 R /Annots [${refs((a) => a.page === i)}] ${named(p.keys ?? "")} >>`,
      stream("", content(p)),
    ]),
    ...annots.flatMap(({ box: [x, y, w, h], keys, look, page }, k) => [
      `<< /Type /Annot /P ${pageAt(page)} 0 R /Rect [${x} ${HEIGHT - y - h} ${x + w} ${HEIGHT - y}] ${named(keys)} ${look === undefined ? "" : `/AP << /N ${annotAt(k) + 1} 0 R >>`} >>`,
      look === undefined ? "null" : stream(`/Type /XObject /Subtype /Form /BBox [0 0 ${w} ${h}] /Resources << /Font << /F1 3 0 R /ZaDb 4 0 R >> >>`, look),
    ]),
    ...objects.map(named),
  ]);
}

/** A text field's keys. */
export const textField = (name: string, value = "", more = ""): string =>
  `/Subtype /Widget /FT /Tx /T (${name}) ${value === "" ? "" : `/V (${escaped(value)})`} /DA (/Helv 11 Tf 0 g) /F 4 ${more}`;
/** A checkbox's keys, which is on where `on` says so. */
export const checkbox = (name: string, on = false): string =>
  `/Subtype /Widget /FT /Btn /T (${name}) /V /${on ? "Yes" : "Off"} /AS /${on ? "Yes" : "Off"} /F 4 /AP << /N << /Yes {o0} /Off {o1} >> >>`;
/** The looks of a checkbox: a tick, and nothing. */
export const BOX_LOOKS: readonly string[] = ["q BT /ZaDb 9 Tf 1 2 Td (4) Tj ET Q", ""].map((d) =>
  stream("/Type /XObject /Subtype /Form /BBox [0 0 12 12] /Resources << /Font << /ZaDb 4 0 R >> >>", d),
);

/** A page whose lines are in any script, in a typeface that numbers its letters as the lines first use them. */
export function inScript(lines: readonly string[]): Uint8Array {
  const letters = [...new Set(lines.flatMap((l) => [...l]))];
  const hex = (n: number, digits: number): string => n.toString(16).padStart(digits, "0");
  const code = (ch: string): string => hex(33 + letters.indexOf(ch), 2);
  const drawn = lines.map((l, k) => `BT /F9 11 Tf 72 ${HEIGHT - 100 - 40 * k} Td <${[...l].map(code).join("")}> Tj ET`).join("\n");
  return pdf([{ drawn, keys: "/Resources << /Font << /F9 {o1} >> >>" }], { objects: lettered(letters.map((ch) => [code(ch), hex(ch.charCodeAt(0), 4)])) });
}
/** A typeface as the second of two objects, each letter `600` wide or as `widths` says from the code 33 on, and the first, the table that says what its codes mean. */
export const lettered = (codes: readonly (readonly [code: string, unicode: string])[], widths: readonly number[] = Array(223).fill(600)): [string, string] => [
  stream("", `begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n${codes.length} beginbfchar\n${codes.map(([code, unicode]) => `<${code}> <${unicode}>`).join("\n")}\nendbfchar endcmap`),
  `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar ${32 + widths.length} /Widths [${widths.join(" ")}] /ToUnicode {o0} >>`,
];
/** A page with a line in a typeface that viewers have themselves, whose letters are numbered as an encoding by name has it. */
export const eastAsian = (encoding: string, codes: string): Uint8Array =>
  pdf([{ drawn: `BT /F9 14 Tf 72 742 Td <${codes}> Tj ET`, keys: "/Resources << /Font << /F9 {o0} >> >>" }], {
    objects: [
      `<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding /${encoding} /DescendantFonts [{o1}] >>`,
      "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> /DW 1000 /W [1 16 300 17 26 500 27 95 900 231 632 500] /FontDescriptor {o2} >>",
      "<< /Type /FontDescriptor /FontName /HeiseiMin-W3 /Flags 6 /FontBBox [-123 -257 1001 910] /ItalicAngle 0 /Ascent 709 /Descent -241 /CapHeight 709 /StemV 69 >>",
    ],
  });
