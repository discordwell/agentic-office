// A PDF form of text fields, each with its value and the look drawn of it, which may differ. Test code only.
import { pdfBytes, stream } from "./pdf-bytes.ts";

export interface Field {
  readonly name: string;
  readonly value: string;
  /** What a viewer says of it where the pointer rests; its name where none is given. */
  readonly tip?: string;
  /** The words its look draws, "" for none; null for no look. */
  readonly drawn: string | null;
}

/** A form of text fields, one under the other, each with its value and the look drawn of it. */
export function formOf(fields: readonly Field[]): Uint8Array {
  const FIRST = 6;
  const refs = fields.map((_, k) => `${FIRST + 2 * k} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 5 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
    stream("", fields.map(({ name }, k) => `BT /F1 11 Tf 72 ${700 - 30 * k} Td (${name}) Tj ET`).join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...fields.flatMap(({ name, value, drawn, tip = name }, k) => [
      `<< /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${name.toLowerCase()}) /TU (${tip}) /V (${value}) /DA (/Helv 11 Tf 0 g) /F 4 /Re#63t [140 ${694 - 30 * k} 400 ${712 - 30 * k}]${drawn === null ? "" : ` /AP << /N ${FIRST + 2 * k + 1} 0 R >>`} >>`,
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 260 18] /Resources << /Font << /Helv 5 0 R >> >>", drawn === null || drawn === "" ? "/Tx BMC EMC" : `/Tx BMC q BT /Helv 11 Tf 2 5 Td (${drawn}) Tj ET Q EMC`),
    ]),
  ]);
}
