// core/pdf/sig: signatures as read, the digest check through kernel/crypto, and what DocMDP, FieldMDP and usage
// rights let each operation family do. The core says intact, never valid.
export { readCms, OID, type CmsRead } from "./cms.ts";
export { checkDigest, rangeBytes, type DigestRead, type DigestVerdict } from "./digest.ts";
export { permissionsOf, permitOf, rightsOf, rowsOf, type FilePermissions } from "./rights.ts";
export { digestDetails, readSignatures } from "./signatures.ts";
export { unsigned } from "./unsigned.ts";
