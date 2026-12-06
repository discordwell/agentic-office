// A preset shape's adjust values (ECMA-376 20.1.9.5 a:avLst): each a:gd written as "val N", by its name. A guide of
// another formula is left out; a shape with none written takes its preset's defaults.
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
