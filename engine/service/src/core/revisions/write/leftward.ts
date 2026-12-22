// The properties of words by the way they run: a paragraph's w:bidi, under which w:jc's left is the page's right edge, and
// a run's w:rtl, under which Word draws its bold, italic and size by their twins for such scripts.
import { PPR_ORDER, type PItem } from "./para.ts";
import type { W } from "./xml.ts";

/** Which way a paragraph is to run, and what stands around it. */
export interface Way {
  readonly left: boolean;
  /** Its style says that it runs to the left. */
  readonly styled: boolean;
  /** It is a table's cell's, whose edge is that of its column: the figures under a header stay under it. */
  readonly cell: boolean;
  /** Its w:bidi and w:jc, "" for none, before the pending change that turned it, which they take back. */
  readonly was?: { readonly bidi: string; readonly jc: string };
}

/** `items` with `xml` as their only `name`, at its schema place; "" for none. */
function put(items: readonly PItem[], name: string, xml: string): PItem[] {
  const kept = items.filter((x) => x.name !== name);
  if (xml === "") return kept;
  const at = kept.findIndex((x) => PPR_ORDER.indexOf(x.name) > PPR_ORDER.indexOf(name));
  return at < 0 ? [...kept, { name, xml }] : [...kept.slice(0, at), { name, xml }, ...kept.slice(at)];
}

/**
 * `items` running `way`. An alignment to the edge that such words start from is w:jc's left, whichever way they run; in
 * a cell turned to the right, one at the page's right edge stays there.
 */
export function turnedProps(w: W, items: readonly PItem[], way: Way): PItem[] {
  if (way.was !== undefined) return put(put(items, "w:bidi", way.was.bidi), "w:jc", way.was.jc);
  const { left, styled, cell } = way;
  const jc = items.find((x) => x.name === "w:jc")?.xml ?? "";
  const side = !left && cell && /"left"/u.test(jc) ? "right" : "left";
  const bidi = left === styled ? "" : left ? `<${w.el("bidi")}/>` : `<${w.el("bidi")} ${w.el("val")}="0"/>`;
  return put(put(items, "w:bidi", bidi), "w:jc", jc.replace(/"(?:left|right|end)"/u, `"${side}"`));
}

const TWINS = ["w:b", "w:i", "w:sz"];

/** `items` with w:rtl, and with the twin that Word draws such words by of each bold, italic and size that has none. */
export function turnedItems(
  w: W,
  had: readonly PItem[],
  f: { readonly bold?: boolean; readonly italic?: boolean; readonly leftward?: boolean },
): PItem[] {
  if (f.leftward === false) return rightwardItems(had);
  const set = [f.bold === undefined ? "" : "w:bCs", f.italic === undefined ? "" : "w:iCs"];
  const items = had.filter((x) => !set.includes(x.name));
  const has = (name: string): boolean => items.some((x) => x.name === name);
  const twins = items.flatMap(({ name, xml }) =>
    TWINS.includes(name) && !has(`${name}Cs`) ? [{ name: `${name}Cs`, xml: xml.replace(/^(<[^\s/>]+)/u, "$1Cs") }] : [],
  );
  const rtl = has("w:rtl") ? [] : [{ name: "w:rtl", xml: `<${w.el("rtl")}/>` }];
  return [...items, ...twins, ...rtl];
}

/** `items` without w:rtl, the bold, italic and size that Word drew such words by alone now those of any others. */
function rightwardItems(items: readonly PItem[]): PItem[] {
  const has = (name: string): boolean => items.some((x) => x.name === name);
  const plain = TWINS.flatMap((name) => {
    const twin = has(name) ? undefined : items.find((x) => x.name === `${name}Cs`);
    return twin === undefined ? [] : [{ name, xml: twin.xml.replace(/^(<[^\s/>]+)Cs/u, "$1") }];
  });
  return [...items.filter((x) => x.name !== "w:rtl"), ...plain];
}
