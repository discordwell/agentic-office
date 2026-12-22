// The properties of words that run from right to left: a paragraph's w:bidi, under which w:jc's left is the page's right
// edge, and a run's w:rtl, under which Word draws its bold, italic and size by their twins for such scripts.
import { PPR_ORDER, type PItem } from "./para.ts";
import type { W } from "./xml.ts";

/** `items` with w:bidi at its schema place, and an alignment to the right as the left that is a bidi paragraph's right. */
export function leftwardProps(w: W, items: readonly PItem[]): PItem[] {
  const kept = items
    .filter((x) => x.name !== "w:bidi")
    .map((x) =>
      x.name === "w:jc" ? { ...x, xml: x.xml.replace(/"(?:right|end)"/u, '"left"') } : x,
    );
  const at = kept.findIndex((x) => PPR_ORDER.indexOf(x.name) > PPR_ORDER.indexOf("w:bidi"));
  const item = { name: "w:bidi", xml: `<${w.el("bidi")}/>` };
  return at < 0 ? [...kept, item] : [...kept.slice(0, at), item, ...kept.slice(at)];
}

/** `items` with w:rtl, and with the twin that Word draws such words by of each bold, italic and size that has none. */
export function leftwardItems(
  w: W,
  had: readonly PItem[],
  f: { readonly bold?: boolean; readonly italic?: boolean },
): PItem[] {
  const set = [f.bold === undefined ? "" : "w:bCs", f.italic === undefined ? "" : "w:iCs"];
  const items = had.filter((x) => !set.includes(x.name));
  const has = (name: string): boolean => items.some((x) => x.name === name);
  const twins = items.flatMap(({ name, xml }) =>
    ["w:b", "w:i", "w:sz"].includes(name) && !has(`${name}Cs`)
      ? [{ name: `${name}Cs`, xml: xml.replace(/^(<[^\s/>]+)/u, "$1Cs") }]
      : [],
  );
  const rtl = has("w:rtl") ? [] : [{ name: "w:rtl", xml: `<${w.el("rtl")}/>` }];
  return [...items, ...twins, ...rtl];
}
