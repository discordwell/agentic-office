// Several Word files as one, each after the other with its own look (ao new <file.docx> --from <a.docx> <b.docx>). The
// first file's package takes the others': each file is a section or more of its own, on new pages, with its page set-up,
// headers, footers and page numbers; what a file may name once, a style, a list, a note, a bookmark, an id, is renamed
// where another file has the name (ids.ts, styles.ts, lists.ts); a field shows what it showed (fields.ts).
import { savePackage } from "../opc/index.ts";
import { readFile, type FileRead, type JoinFile } from "./file.ts";
import { Incoming } from "./incoming.ts";
import { Joining } from "./joining.ts";

export type { JoinFile } from "./file.ts";

export type JoinOutcome =
  /** `sections`: how many each file has in the joined one. */
  | { readonly ok: true; readonly bytes: Uint8Array; readonly sections: readonly number[] }
  /** `file`: the one that cannot be joined, null where the joined file itself could not be made. */
  | { readonly ok: false; readonly file: string | null; readonly detail: string };

/** The files joined in their order, or the first that cannot be and why. */
export function joinDocuments(files: readonly JoinFile[]): JoinOutcome {
  const reads: FileRead[] = [];
  for (const file of files) {
    const read = readFile(file);
    if (typeof read === "string") return { ok: false, file: file.name, detail: read };
    reads.push(read);
  }
  const [first] = reads;
  if (first === undefined) return { ok: false, file: null, detail: "no file was given" };
  const j = new Joining(reads, first);
  const sections = reads.map((f, k) => new Incoming(j, f, k === 0).bring(k < reads.length - 1));
  j.finish();
  const made = j.fill.finish();
  return made.ok ? { ok: true, bytes: savePackage(made.doc), sections } : { ok: false, file: null, detail: made.refusal.detail };
}
