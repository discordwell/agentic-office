// A preset shape's adjust values (ECMA-376 20.1.9.5 a:avLst): each a:gd written as "val N", by its name. A guide of
// another formula is left out; a shape with none written takes its preset's defaults. And a drawn shape's connection
// sites (20.1.9.10 a:cxnLst), with its guides.
import type { XmlTokens } from "../xml/tokenize.ts";
import type { PieceModel } from "./model.ts";
import { A, attr, int, kid, kids } from "./xml.ts";

export function adjustsOf(t: XmlTokens, spPr: number | undefined): Pick<PieceModel, "adjusts"> {
  const prst = spPr === undefined ? undefined : kid(t, spPr, "prstGeom", A);
  const av = prst === undefined ? undefined : kid(t, prst, "avLst", A);
  if (av === undefined) return {};
  const out: Record<string, number> = {};
  for (const gd of kids(t, av, "gd", A)) {
    const name = attr(t, gd, "name");
    const val = int(/^val\s+(.+)$/u.exec(attr(t, gd, "fmla") ?? "")?.[1]);
    if (name !== undefined && val !== null) out[name] = val;
  }
  return Object.keys(out).length === 0 ? {} : { adjusts: out };
}

/** a:custGeom's a:cxnLst, each site's angle, x and y as written, with its a:avLst and a:gdLst; nothing with none. */
export function ownSitesOf(t: XmlTokens, spPr: number | undefined): Pick<PieceModel, "ownSites"> {
  const geom = spPr === undefined ? undefined : kid(t, spPr, "custGeom", A);
  const list = geom === undefined ? undefined : kid(t, geom, "cxnLst", A);
  if (geom === undefined || list === undefined) return {};
  const cxn = kids(t, list, "cxn", A).flatMap((c): [string, string, string][] => {
    const pos = kid(t, c, "pos", A);
    const [x, y] = pos === undefined ? [] : [attr(t, pos, "x"), attr(t, pos, "y")];
    return x === undefined || y === undefined ? [] : [[attr(t, c, "ang") ?? "0", x, y]];
  });
  if (cxn.length === 0) return {};
  const gd = ["avLst", "gdLst"].flatMap((name) => {
    const l = kid(t, geom, name, A);
    return l === undefined
      ? []
      : kids(t, l, "gd", A).map((g): [string, string] => [attr(t, g, "name") ?? "", attr(t, g, "fmla") ?? ""]);
  });
  return { ownSites: { gd, cxn } };
}
