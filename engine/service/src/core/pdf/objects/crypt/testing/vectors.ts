// Files qpdf 12.3.2 encrypted: `qpdf source.pdf --encrypt --user-password=<user> --owner-password=pd24-owner
// --bits=128 <flags> -- out.pdf`, source.pdf written by buildPdf (../../testing/build.ts) with the values that
// crypt.test.ts's SOURCE_SEEN reads back. qpdf renumbers objects as it writes, so a test reaches each value through
// the catalog.
import { readFileSync } from "node:fs";
import { join } from "node:path";

const file = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(join(import.meta.dirname, `${name}.pdf`)));

/** --use-aes=y: AES-128 strings and streams. */
export const AES: Uint8Array = file("aes");
/** --use-aes=y --cleartext-metadata: /EncryptMetadata false, the XMP stream plain. */
export const AES_CLEAR_METADATA: Uint8Array = file("aes-clear");
/** --use-aes=y with the user password "pd24-user". */
export const AES_USER_PASSWORD: Uint8Array = file("aes-user");
/** --object-streams=generate --use-aes=y: the dictionaries in an AES-encrypted object stream. */
export const AES_OBJECT_STREAMS: Uint8Array = file("aes-objstm");
/** --allow-weak-crypto --use-aes=n --force-V4: /V 4 /R 4 with a /CFM /V2 crypt filter, which is RC4. */
export const RC4_CRYPT_FILTER: Uint8Array = file("rc4-v4");

export const XMP =
  '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"/></x:xmpmeta><?xpacket end="w"?>';
export const CONTENT = "BT /F1 12 Tf (Hello, encrypted world) Tj ET";
export const APPEARANCE = "/Tx BMC (Ada Lovelace) Tj EMC";
export const SIGNATURE_CONTENTS = "3082000102030405060708090a0b0c0d0e0f";
