// A picture ao drew, for a test that holds it against one of another file or page: its bytes without the note ao puts
// in it of which content it shows (picture-shows.ts), which differs wherever the files do.
import { readFileSync } from "node:fs";

/** The bytes of the PNG at `path`, every chunk but ao's note, as a text that compares. */
export function unmarkedPicture(path: string): string {
  const png = readFileSync(path);
  const kept = [png.subarray(0, 8)];
  for (let at = 8; at < png.length; ) {
    const end = at + 12 + png.readUInt32BE(at);
    if (!png.toString("latin1", at + 4, end).startsWith("tEXtao-shows\0")) kept.push(png.subarray(at, end));
    at = end;
  }
  return Buffer.concat(kept).toString("base64");
}
