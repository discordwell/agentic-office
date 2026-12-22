// A PDF locked against changes that opens for everybody, in a cipher the PDF session does not read, as a plain copy in
// a folder of its own: ao look draws it from there. The file itself keeps its lock, and nothing is saved from the copy.
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDF_OPEN_LIMITS, type PdfEngine } from "@agentic-office/contracts";
import { pathsOf, type Paths } from "@agentic-office/host/state";

/** The copy, under the file's own name; null for a file that asks for a password. Its folder is the caller's to remove. */
export async function plainCopy(p: Paths, engine: PdfEngine): Promise<Paths | null> {
  const plain = (await engine.unlocked?.(new Uint8Array(readFileSync(p.file)), PDF_OPEN_LIMITS.openMs)) ?? null;
  if (plain === null) return null;
  const copy = join(mkdtempSync(join(tmpdir(), "ao-look-")), p.name);
  writeFileSync(copy, plain);
  return pathsOf(copy);
}
