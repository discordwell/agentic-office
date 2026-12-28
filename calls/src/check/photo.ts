// What a photo's own data say beside its picture (Exif, in a JPEG's first segments): who took it, and where.
const [ARTIST, COPYRIGHT, PLACE] = [0x013b, 0x8298, 0x8825];

export interface PhotoSays {
  readonly people: readonly string[];
  /** It has the place where it was taken. */
  readonly place: boolean;
}

/** Null for a photo that says neither, and for what is no JPEG. */
export function photoSays(file: Uint8Array): PhotoSays | null {
  const v = new DataView(file.buffer, file.byteOffset, file.byteLength);
  if (file.length < 4 || v.getUint16(0) !== 0xffd8) return null;
  for (let at = 2; at + 4 < file.length && v.getUint8(at) === 0xff; at += 2 + v.getUint16(at + 2)) {
    const [marker, long] = [v.getUint8(at + 1), v.getUint16(at + 2)];
    if (marker === 0xda || long < 2) return null;
    if (marker === 0xe1 && new TextDecoder("latin1").decode(file.subarray(at + 4, at + 10)) === "Exif\0\0") return ofTiff(file.subarray(at + 10, at + 2 + long));
  }
  return null;
}

function ofTiff(data: Uint8Array): PhotoSays | null {
  const v = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (data.length < 8) return null;
  const little = v.getUint16(0) === 0x4949;
  const first = v.getUint32(4, little);
  if (first + 2 > data.length) return null;
  const people: string[] = [];
  let place = false;
  for (let k = 0; k < v.getUint16(first, little); k++) {
    const at = first + 2 + 12 * k;
    if (at + 12 > data.length) break;
    const [tag, count] = [v.getUint16(at, little), v.getUint32(at + 4, little)];
    if (tag === PLACE) place = true;
    if (tag !== ARTIST && tag !== COPYRIGHT) continue;
    const from = count <= 4 ? at + 8 : v.getUint32(at + 8, little);
    const said = new TextDecoder().decode(data.subarray(from, from + count)).replace(/\0+/gu, " ").trim();
    if (said !== "") people.push(said);
  }
  return people.length === 0 && !place ? null : { people: [...new Set(people)], place };
}
