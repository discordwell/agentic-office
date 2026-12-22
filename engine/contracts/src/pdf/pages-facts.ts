// What a page list (the `pages` op, and a new PDF made from other PDFs' pages) carried with its pages and what it
// could not, by the file the pages came from, so a receipt names each thing left out and never implies it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

/** One file's part of the result: what went with its pages and what did not. */
export interface ActingBookmark {
  readonly title: string;
  /** null: it runs a script. */
  readonly file: string | null;
}

export interface PagesFileFacts {
  /** The attached file's name; null for the file the pages are written into. */
  readonly file: string | null;
  /** Form fields that came with their values, notes and marks, links and bookmarks carried. */
  readonly fields: number;
  readonly notes: number;
  readonly links: number;
  readonly bookmarks: number;
  /**
   * A field renamed because its name was taken: by a field of `file`, null for the file the pages are written into, or
   * by the field `read`, whose script reads a field of that name that did not come.
   */
  readonly renamed: readonly {
    readonly was: string;
    readonly now: string;
    readonly takenBy: { readonly file: string | null } | { readonly read: string };
  }[];
  /**
   * Where a script may name a renamed field in a way ao does not read, so that it may still name another file's: the
   * fields by their names in the result, and the file's pages whose own script or a link's does.
   */
  readonly unread: { readonly fields: readonly string[]; readonly pages: readonly number[] };
  /**
   * Fields computed from fields of the file that did not come, by their names there; `now`: the file whose fields have
   * those names in the result, null inside it for the file the pages were written into, and null where none has.
   */
  readonly apart: readonly {
    readonly field: string;
    readonly of: readonly string[];
    readonly now: { readonly file: string | null } | null;
  }[];
  /** Signature fields left out: a signature covers its own file only. */
  readonly signatures: readonly { readonly field: string; readonly signer: string | null }[];
  /** The titles of bookmarks whose page was taken out. */
  readonly droppedBookmarks: readonly string[];
  /** Bookmarks carried that open no page: one that runs a script, or opens the `file` it names or runs, "" for none named. */
  readonly actingBookmarks: readonly ActingBookmark[];
  /**
   * The page labels a viewer gave its first and last page here, "iv" and "A-7", which the result does not carry; null
   * where it does, or where they are its page numbers there too.
   */
  readonly labels: { readonly first: string; readonly last: string } | null;
  /** Its pages in the result, from 1, that it lists again, which come once each. */
  readonly listedAgain: readonly number[];
  /** Links to a page that was taken out. */
  readonly droppedLinks: number;
  /** The file's own scripts, which run on opening or on its document, were not carried. */
  readonly scripts: boolean;
  /** Files attached to the file, not carried. */
  readonly attachments: number;
  /** The second layer of its form (XFA), left out: it describes the pages as they were. */
  readonly secondLayer: boolean;
  /** The layers (optional content) its pages hold, and the names of those switched off, which stay so. */
  readonly layers: { readonly count: number; readonly off: readonly string[] };
}

export interface PagesFacts {
  /** The pages of the result. */
  readonly count: number;
  /** In the order of each file's first page in the result. */
  readonly files: readonly PagesFileFacts[];
  /** "dropped": a file had tags that the result cannot keep, so it has none. */
  readonly tags: "kept" | "dropped" | "none";
  /** A new file's title and author, its first file's; null for a file that keeps its own. */
  readonly about: { readonly title: string | null; readonly author: string | null } | null;
}

const n = z.number().int().min(0);
const PagesFileFactsSchema: Schema<PagesFileFacts> = z.strictObject({
  file: z.nullable(z.string()),
  fields: n,
  notes: n,
  links: n,
  bookmarks: n,
  renamed: z.array(
    z.strictObject({
      was: z.string(),
      now: z.string(),
      takenBy: z.union([
        z.strictObject({ file: z.nullable(z.string()) }),
        z.strictObject({ read: z.string() }),
      ]),
    }),
  ),
  unread: z.strictObject({ fields: z.array(z.string()), pages: z.array(z.number().int().min(1)) }),
  apart: z.array(z.strictObject({ field: z.string(), of: z.array(z.string()), now: z.nullable(z.strictObject({ file: z.nullable(z.string()) })) })),
  signatures: z.array(z.strictObject({ field: z.string(), signer: z.nullable(z.string()) })),
  droppedBookmarks: z.array(z.string()),
  actingBookmarks: z.array(z.strictObject({ title: z.string(), file: z.nullable(z.string()) })),
  labels: z.nullable(z.strictObject({ first: z.string(), last: z.string() })),
  listedAgain: z.array(z.number().int().min(1)),
  droppedLinks: n,
  scripts: z.boolean(),
  attachments: n,
  secondLayer: z.boolean(),
  layers: z.strictObject({ count: n, off: z.array(z.string()) }),
});
export const PagesFactsSchema: Schema<PagesFacts> = z.strictObject({
  count: z.number().int().min(1),
  files: z.array(PagesFileFactsSchema),
  tags: z.enum(["kept", "dropped", "none"]),
  about: z.nullable(z.strictObject({ title: z.nullable(z.string()), author: z.nullable(z.string()) })),
});
