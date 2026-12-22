// Where ao copies a document to lay it out or draw it: each time in a new folder of the system's temporary one, or in
// the folder this process was given for all of them, which goes once the process has ended, however it did.
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/** Set in the environment of a process that may be ended in the midst of its work: the folder all its copies go to. */
export const COPIES_VAR = "AO_COPIES";

export const copyFolder = (prefix: string): string => mkdtempSync(join(process.env[COPIES_VAR] ?? tmpdir(), prefix));
