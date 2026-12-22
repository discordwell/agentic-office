// The links of a table of contents. Word makes an entry a link to a bookmark its heading holds and its page number a
// field that shows the page the bookmark is on, so a rebuilt entry is both where the old ones were. A heading with no
// such bookmark, as one a save adds, gives an entry of words alone, which the next update in Word links.
import { attr, type Named } from "../wml/index.ts";
import { textContent, TOKEN } from "../xml/index.ts";
import { paraOf, type TocField } from "./fields.ts";

export interface ContentsLinks {
  /** The old entries are links; their page numbers are fields. */
  readonly linked: boolean;
  readonly paged: boolean;
  /** The bookmark an entry of the heading in paragraph `heading` leads to, or null. */
  readonly to: (heading: number) => string | null;
}

/** The names Word gives the bookmarks it makes for a table of contents. */
const MADE = /^_Toc\d+$/u;
const LINK = /\bHYPERLINK\s+\\l\s+"([^"]+)"/gu;
const PAGE = /\bPAGEREF\s+(\S+)/gu;

/** The paragraph that holds element `i`, or the next paragraph when `i` is between two; -1 for none. */
export function paraAt(n: Named, i: number): number {
  let p = paraOf(n, i);
  for (let j = i + 1; p < 0 && j < n.t.count; j++) if (n.name[j] === "w:p") p = j;
  return p;
}

/** Each heading's bookmarks, by its paragraph; `moved`: where a paragraph a pending move took away stands now. */
export function bookmarksByPara(
  n: Named,
  moved: ReadonlyMap<number, number>,
): ReadonlyMap<number, readonly string[]> {
  const out = new Map<number, string[]>();
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:bookmarkStart") continue;
    const at = paraAt(n, i);
    const p = moved.get(at) ?? at;
    out.set(p, [...(out.get(p) ?? []), attr(n, i, "w", "name") ?? ""]);
  }
  return out;
}

/** What the old entries of `f` lead to, which the entries that take their place do too. */
export function contentsLinks(
  n: Named,
  f: TocField,
  bookmarks: ReadonlyMap<number, readonly string[]>,
): ContentsLinks {
  const links: string[] = [];
  let code = "";
  for (const p of f.paras)
    for (let i = p.at; i < (n.t.pair[p.at] ?? p.at); i++) {
      if (n.name[i] === "w:hyperlink" && n.t.kind[i] === TOKEN.start)
        links.push(attr(n, i, "w", "anchor") ?? "");
      if (n.name[i] === "w:instrText") code += textContent(n.t, i);
    }
  links.push(...[...code.matchAll(LINK)].map((m) => m[1] ?? ""));
  const pages = [...code.matchAll(PAGE)].map((m) => m[1] ?? "");
  const held = new Set([...links, ...pages].filter((x) => x !== ""));
  return {
    linked: links.some((x) => x !== ""),
    paged: pages.length > 0,
    to: (heading) => {
      const names = held.size === 0 ? [] : (bookmarks.get(heading) ?? []);
      return names.find((x) => held.has(x)) ?? names.find((x) => MADE.test(x)) ?? null;
    },
  };
}
