// The styles the joined file has while files go into it: the first file's own, and those the others brought, each by
// what it states and shows, so that a style of another file finds the one that looks as it does.
import type { Named } from "../wml/index.ts";
import type { FileLists } from "./lists.ts";
import { over, type Look } from "./looks.ts";
import { EMPTY, KINDS, Sheet, type Kind } from "./sheet.ts";
import type { Rethemed } from "./theme.ts";

/** One style of the joined file. */
export interface Known {
  readonly kind: Kind;
  /** The name it has in the file it is of, lower case. */
  readonly name: string;
  /** null: a paragraph with no style named, where the file has no Normal. */
  readonly id: string | null;
  /** What its chain states, and what a paragraph of it shows outside a table. */
  readonly stated: Look;
  readonly shown: Look;
  /** Its list's look, "" for none, and whose list it is. */
  readonly numbers: string;
  readonly lists: FileLists | null;
  /** It is the first file's own, and none that another file brought. */
  readonly leads: boolean;
}

const idOf = (name: string): string => name.replace(/[^\p{L}\p{N}]/gu, "") || "Style";

/** The joined file's styles: the first file's, and those the others brought. */
export class JoinedStyles {
  readonly sheet: Sheet;
  readonly known: Known[] = [];
  readonly added: string[] = [];
  /** The names of the styles other files brought, as their files have them. */
  readonly brought: string[] = [];
  private readonly ids = new Set<string>();
  private readonly names = new Set<string>();

  /** `lists`: the first file's own. `byName`: a style of the joined file's names is that style, whatever its look. */
  readonly byName: boolean;

  constructor(n: Named | null, theme: Rethemed, lists: FileLists, byName: boolean) {
    this.sheet = new Sheet(n, theme);
    this.byName = byName;
    for (const [id, s] of this.sheet.byId) {
      this.ids.add(id.toLowerCase());
      this.names.add(s.name.toLowerCase());
      if (!KINDS.has(s.kind)) continue;
      const stated = this.sheet.stated(id);
      const num = this.sheet.numPr(id);
      this.known.push({
        kind: s.kind as Kind,
        name: s.name.toLowerCase(),
        id,
        stated,
        shown: over(this.sheet.defaults, stated),
        numbers: num === null ? "" : lists.look(num, id),
        lists: num === null ? null : lists,
        leads: true,
      });
    }
    if (!this.sheet.ofKind.has("paragraph"))
      this.known.push({ kind: "paragraph", name: "normal", id: null, stated: EMPTY, shown: this.sheet.defaults, numbers: "", lists: null, leads: true });
  }

  hasName(name: string): boolean {
    return this.names.has(name.toLowerCase());
  }

  /** A style name no style has, and its id. */
  fresh(name: string): { readonly name: string; readonly id: string } {
    const free = (base: string, taken: ReadonlySet<string>, sep: string): string => {
      for (let k = 1; ; k++) {
        const x = k === 1 ? base : base.endsWith(")") ? `${base.slice(0, -1)}${sep}${k})` : `${base}${sep}${k}`;
        if (!taken.has(x.toLowerCase())) return x;
      }
    };
    const out = { name: free(name, this.names, " "), id: free(idOf(name), this.ids, "") };
    this.names.add(out.name.toLowerCase());
    this.ids.add(out.id.toLowerCase());
    return out;
  }
}
