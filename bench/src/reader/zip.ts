/// <reference types="node" />
// The bench's ZIP layer, on yauzl: a different reader from the core's on purpose. It keeps the raw central directory,
// so a check can see two entries that reduce to one part name, which a map by name would hide.
import { inflateRawSync } from "node:zlib";
import yauzl from "yauzl";

export interface ZipEntry {
  /** As the central directory spells it: not decoded to a part name, not deduplicated. */
  readonly name: string;
  readonly method: number;
  readonly compressedSize: number;
  readonly size: number;
  readonly crc32: number;
  readonly dosDate: number;
  readonly dosTime: number;
  readonly data: Uint8Array;
}

/** Every entry in central-directory order. Rejects a corrupt archive, as yauzl reports it, and an entry whose data
 * does not fit the archive or inflates to another size than its directory records. */
export async function readZip(bytes: Uint8Array): Promise<readonly ZipEntry[]> {
  const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const zip = await yauzl.fromBufferPromise(buffer, {
    lazyEntries: true,
    validateEntrySizes: true,
    strictFileNames: true,
  });
  const out: ZipEntry[] = [];
  try {
    for await (const entry of zip.eachEntry()) {
      if (entry.fileName.endsWith("/")) continue;
      if (entry.isEncrypted()) throw new Error(`zip: ${entry.fileName} is encrypted`);
      // yauzl reads the local header; the entry's bytes are then inflated in one call, not through a stream.
      const { fileDataStart } = await zip.readLocalFileHeaderPromise(entry, { minimal: true });
      const end = fileDataStart + entry.compressedSize;
      if (end > buffer.length)
        throw new Error(`zip: ${entry.fileName} runs past the end of the archive`);
      const raw = buffer.subarray(fileDataStart, end);
      let data: Buffer;
      if (entry.compressionMethod === 0) data = raw;
      else if (entry.compressionMethod === 8) data = inflateRawSync(raw);
      else
        throw new Error(
          `zip: ${entry.fileName} uses compression method ${entry.compressionMethod}`,
        );
      if (data.length !== entry.uncompressedSize)
        throw new Error(
          `zip: ${entry.fileName} holds ${data.length} bytes, its directory says ${entry.uncompressedSize}`,
        );
      out.push({
        name: entry.fileName,
        method: entry.compressionMethod,
        compressedSize: entry.compressedSize,
        size: entry.uncompressedSize,
        crc32: entry.crc32,
        dosDate: entry.lastModFileDate,
        dosTime: entry.lastModFileTime,
        data: new Uint8Array(data),
      });
    }
  } finally {
    zip.close();
  }
  return out;
}
