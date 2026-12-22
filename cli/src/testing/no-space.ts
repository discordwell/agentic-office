// Loaded into an ao process before its own code (NODE_OPTIONS=--import): the disk holds no more bytes (ENOSPC) for the
// first file whose path ends in NO_SPACE_FOR written after the document itself, or, where that is empty, for the
// document.
import fs from "node:fs";
import { basename } from "node:path";
import { syncBuiltinESMExports } from "node:module";

const { writeFileSync } = fs;
const document = process.env["NO_SPACE_BESIDE"] ?? "";
const wanted = process.env["NO_SPACE_FOR"] ?? "";
let wrote = wanted === "";
let refused = false;
Object.assign(fs, {
  writeFileSync: (path: string, data: string | Uint8Array, options?: fs.WriteFileOptions): void => {
    const name = basename(String(path));
    const own = name.startsWith(`.${document}.`) && name.endsWith(".tmp");
    if (wrote && !refused && (wanted === "" ? own : name.startsWith(`.${wanted}.`))) {
      refused = true;
      throw Object.assign(new Error("ENOSPC: no space left on device, write"), { code: "ENOSPC" });
    }
    wrote ||= own;
    writeFileSync(path, data, options);
  },
});
syncBuiltinESMExports();
