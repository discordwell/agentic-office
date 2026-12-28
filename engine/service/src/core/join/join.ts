// Several Word files as one, each after the other with its own look (ao new <file.docx> --from <a.docx> <b.docx>). The
// first file's package takes the others': each file is a section or more of its own, on new pages, with its page set-up,
// headers, footers and page numbers; what a file may name once, a style, a list, a note, a bookmark, an id, is renamed
// where another file has the name (ids.ts, styles.ts, lists.ts); a field shows what it showed (fields.ts). Given a file
// whose look they take (--like), its package takes them all, and a style it names is its own for every file.
import { savePackage } from "../opc/index.ts";
import { countedOn } from "./counts-on.ts";
import { readFile, type FileRead, type JoinFile } from "./file.ts";
import { lessOwn } from "./goes-on.ts";
import { Incoming } from "./incoming.ts";
import { Joining } from "./joining.ts";
import { cannotJoin, plainPackage, staysOf, type Behind } from "./stays.ts";

export type { JoinFile } from "./file.ts";
export type { Behind } from "./stays.ts";

export type JoinOutcome =
  /**
   * `sections`: how many each file has in the joined one; `styles`: the names of those the files brought; `behind`: what
   * of a file the joined one does not have, by its place among them.
   */
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly sections: readonly number[];
      /** The captions that count on from one file into the next and show the numbers of their own file still, by the names of their fields. */
      readonly uncounted: readonly string[];
      /** Captions count on, and a list of them shows the numbers that they had. */
      readonly captionsListed: boolean;
      readonly styles: readonly string[];
      /** The title line of each file that was to go in without one; null where it began with none, or keeps it. */
      readonly titles: readonly (string | null)[];
      readonly behind: readonly { readonly file: number; readonly what: Behind }[];
    }
  /** Each file that stands in the way and why, as words after its name; no name where the joined file could not be made. */
  | { readonly ok: false; readonly why: readonly { readonly file: string | null; readonly detail: string }[] };

type Read = { readonly name: string; readonly read: FileRead | string; readonly title: string | null };

function readsOf(files: readonly JoinFile[], like: JoinFile | null): Read[] {
  const of = (file: JoinFile, leads: boolean): Read => {
    const { name, doc } = file;
    const no = (read: string): Read => ({ name, read, title: null });
    const why = cannotJoin(doc, leads);
    if (why !== null) return no(why);
    const plain = leads ? plainPackage(doc) : null;
    if (plain?.ok === false) return no(`cannot be joined: ${plain.refusal.detail}`);
    const whole = plain === null ? doc : plain.doc;
    const { doc: cut, title, gone } = lessOwn({ ...file, doc: whole });
    const read = readFile({ ...file, doc: cut }, gone);
    return typeof read === "string" ? no(`cannot be joined: ${read}`) : { name, read, title };
  };
  return [...(like === null ? [] : [of(like, true)]), ...files.map((f, k) => of(f, like === null && k === 0))];
}

/** The files joined in their order, in the look of the emptied file `like` where one is given, or each that cannot be and why. */
export function joinDocuments(files: readonly JoinFile[], like: JoinFile | null = null): JoinOutcome {
  const all = readsOf(files, like);
  const why = all.flatMap(({ name, read }) => (typeof read === "string" ? [{ file: name, detail: read }] : []));
  if (why.length > 0) return { ok: false, why };
  const reads = all.flatMap(({ read }) => (typeof read === "string" ? [] : [read]));
  const [first] = reads;
  if (first === undefined) return { ok: false, why: [{ file: null, detail: "no file was given" }] };
  const j = new Joining(reads, first, like !== null);
  const come = like === null ? reads : reads.slice(1);
  const sections = come.map((f, k) => new Incoming(j, f, f === first).bring(k < come.length - 1));
  j.finish();
  const made = j.fill.finish();
  if (!made.ok) return { ok: false, why: [{ file: null, detail: made.refusal.detail }] };
  // What a file has of itself alone is asked of the file as it was given, before its package was made a plain one.
  const behind = files.flatMap(({ doc }, file) => {
    const f = come[file];
    return f === undefined ? [] : staysOf({ ...f, doc }, f === first).map((what) => ({ file, what }));
  });
  const { doc, left, listed } = j.goOn.size === 0 ? { doc: made.doc, left: [], listed: false } : countedOn(files[0]?.doc ?? made.doc, made.doc, j.goOn);
  return { ok: true, bytes: savePackage(doc), uncounted: left, captionsListed: listed, sections, styles: j.styles.brought, titles: (like === null ? all : all.slice(1)).map((r) => r.title), behind };
}
