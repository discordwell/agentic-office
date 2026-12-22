// ao bring on a PDF: the notes other copies of it hold brought into it, each with its author, dates, colour, look and
// replies (core/pdf/bring). Refused while the folder holds edits no save took. The result is written as one version
// with an undo record, so ao undo takes it back, and the folder is laid out again from it: the answer is the receipt,
// then what open prints, as a Word file's bring answers.
import { randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { bringIntoPdf } from "@agentic-office/service/session/pdf";
import { notesBrought, reasonWords } from "@agentic-office/service/ao/pdf";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import { limitOf, type Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { NOT_ASKED, type Said } from "../verbs.ts";
import { editedPages, readBase, unsavedOf } from "./folder.ts";
import { pdfOpen } from "./verbs.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

const bytesAt = (path: string): Uint8Array => new Uint8Array(readFileSync(path));

/** The edits of the file's folder no save took, or none when it has no folder. */
function edits(p: Paths): string[] {
  const base = readHost(p) === null ? null : readBase(p);
  return base === null ? [] : [...unsavedOf(p, base), ...editedPages(p, base)];
}

/** Each copy's name, its path where two copies have one name. */
function namesOf(copies: readonly string[]): string[] {
  const names = copies.map((c) => basename(c));
  return copies.map((c, i) => {
    const name = names[i] ?? c;
    return names.indexOf(name) === names.lastIndexOf(name) ? name : c;
  });
}

/** `author`: whose notes to bring, null for anyone's; `only`: words the notes to bring hold or mark, none for all. */
export async function pdfBring(
  file: string,
  copies: readonly string[],
  only: readonly string[],
  author: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  const left = edits(p);
  if (left.length > 0)
    return said(
      1,
      `Not brought: ${p.folder}/ holds edits no save took: ${left.join(", ")}. Run ao save first, or ao open --fresh to drop them; nothing was written.`,
    );
  if (readBase(p) === null) {
    const first = await pdfOpen(file, NOT_ASKED, false, env, limit);
    if (first.exit !== 0) return first;
  }
  const host = readHost(p);
  if (host === null) return said(2, `ao: no folder for ${p.name}`);
  const door = new DiskVersionDoor(p, host.file, null);
  const sidecar = aoHost().sidecar(p.file);
  const before = door.onDisk().version;
  const names = namesOf(copies);
  const ports = aoPorts(env, null, limit);
  try {
    const r = await bringIntoPdf(
      { name: p.name, bytes: bytesAt(p.file), version: before },
      copies.map((c, i) => ({ name: names[i] ?? c, bytes: bytesAt(c) })),
      { author, words: only },
      {
        engine: ports.of("pdf").pdfium,
        sidecar,
        entropy: { bytes: (n) => new Uint8Array(randomBytes(n)) },
      },
    );
    switch (r.k) {
      case "shut":
        return said(2, `ao: ${r.name} does not open: ${r.detail}`);
      case "refused":
        return said(1, `Not brought into ${p.name}: ${reasonWords(r.reason, (a) => `{${a}}`, "it is read only, so nothing can be written into it")}. Nothing was written.`);
      case "failed":
        return said(
          1,
          notesBrought(p.name, r.report, "refused"),
          `Nothing was written: the bring's own check found that ${r.why}.`,
        );
      case "nothing":
        return said(0, notesBrought(p.name, r.report, "nothing"));
      case "written":
        break;
    }
    const w = await door.commitWrite({
      file: host.file,
      baseVersion: before,
      bytes: r.bytes,
      via: "tool",
      actor: aoHost().actor(host.author),
      provenance: null,
    });
    if ("staleBase" in w)
      return said(1, `Not brought: ${p.name} changed on disk while ao read it, and nothing was written.`);
    writeUndos(p, [...readUndos(p), { before, after: w.committed }]);
    await sidecar.putAnchorMap(w.committed, r.anchors);
    const open = await pdfOpen(file, NOT_ASKED, false, env, limit);
    if (open.exit !== 0) return open;
    const lines = open.text.split("\n");
    const at = lines.findIndex((l) => l.startsWith(`${p.folder}/ holds the PDF`));
    return said(0, notesBrought(p.name, r.report, "written"), "", ...lines.slice(Math.max(at, 0)));
  } finally {
    await ports.close();
  }
}
