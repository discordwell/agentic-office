// Themes (ECMA-376 Part 1), slide masters with their colour maps and text styles, and slide layouts, each
// reached from its source by relationship type.
import { elements } from "../../reference/xml.ts";
import { colorIn } from "./color.ts";
import type { ClrMap, LayoutRead, MasterRead, Rel, ThemeRead } from "./model.ts";
import type { DeckPackage } from "./package.ts";
import { readShapes } from "./pieces.ts";
import { listStyle } from "./text.ts";
import { at, flag, kid, NS, type XElement } from "./xml.ts";

const P = NS.p;
const A = NS.a;

export const related = (rels: readonly Rel[], type: string): Rel | undefined =>
  rels.find((r) => r.type === type && r.part !== null);

export function readTheme(pkg: DeckPackage, part: string | null): ThemeRead | null {
  const root = part === null ? undefined : pkg.xml(part)?.doc.root;
  if (part === null || root === undefined) return null;
  const elems = kid(root, A, "themeElements");
  const colors: Record<string, string> = {};
  for (const slot of elements(kid(elems, A, "clrScheme") ?? root)) {
    const c = colorIn(slot);
    if (c?.kind === "rgb") colors[slot.local] = c.rgb;
    else if (c?.kind === "system")
      colors[slot.local] = c.lastClr ?? (c.name === "window" ? "FFFFFF" : "000000");
  }
  const scheme = kid(elems, A, "fontScheme");
  const fonts = (local: string): ThemeRead["fonts"]["major"] => {
    const f = kid(scheme, A, local);
    const face = (s: string): string => at(kid(f, A, s), "typeface") ?? "";
    return { latin: face("latin"), ea: face("ea"), cs: face("cs") };
  };
  return {
    part,
    name: at(root, "name") ?? "",
    colors,
    fonts: { major: fonts("majorFont"), minor: fonts("minorFont") },
  };
}

/** p:clrMap, or the p:overrideClrMapping inside p:clrMapOvr; null for a:masterClrMapping or none. */
export function clrMapOf(el: XElement | undefined): ClrMap | null {
  if (el === undefined) return null;
  const map = el.local === "clrMapOvr" ? kid(el, A, "overrideClrMapping") : el;
  if (map === undefined) return null;
  return Object.fromEntries(map.attrs.filter((x) => x.uri === "").map((x) => [x.local, x.value]));
}

function readLayout(pkg: DeckPackage, part: string): LayoutRead {
  const root = pkg.xml(part)?.doc.root;
  if (root === undefined)
    return { part, name: "", type: null, clrMapOvr: null, showMasterShapes: true, pieces: [] };
  return {
    part,
    name: at(kid(root, P, "cSld"), "name") ?? "",
    type: at(root, "type") ?? null,
    clrMapOvr: clrMapOf(kid(root, P, "clrMapOvr")),
    showMasterShapes: flag(at(root, "showMasterSp")) ?? true,
    pieces: readShapes(root),
  };
}

export function readMaster(pkg: DeckPackage, part: string): MasterRead {
  const root = pkg.xml(part)?.doc.root;
  const rels = pkg.rels(part);
  const tx = kid(root, P, "txStyles");
  const layoutIds =
    root === undefined
      ? []
      : elements(kid(root, P, "sldLayoutIdLst") ?? root).filter((e) => e.local === "sldLayoutId");
  const byId = new Map(rels.map((r) => [r.id, r]));
  const listed = layoutIds.flatMap((e) => {
    const rel = byId.get(e.attrs.find((x) => x.uri === NS.r && x.local === "id")?.value ?? "");
    return rel?.part === null || rel === undefined ? [] : [rel.part];
  });
  const extra = rels
    .filter((r) => r.type === "slideLayout" && r.part !== null && !listed.includes(r.part))
    .map((r) => r.part ?? "");
  return {
    part,
    name: at(kid(root, P, "cSld"), "name") ?? "",
    theme: readTheme(pkg, related(rels, "theme")?.part ?? null),
    clrMap: clrMapOf(kid(root, P, "clrMap")) ?? {},
    txStyles: {
      title: listStyle(kid(tx, P, "titleStyle")),
      body: listStyle(kid(tx, P, "bodyStyle")),
      other: listStyle(kid(tx, P, "otherStyle")),
    },
    pieces: root === undefined ? [] : readShapes(root),
    layouts: [...listed, ...extra]
      .filter((p) => pkg.bytes(p) !== undefined)
      .map((p) => readLayout(pkg, p)),
  };
}
