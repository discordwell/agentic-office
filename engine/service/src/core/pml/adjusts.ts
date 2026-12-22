// A preset shape's adjust values (ECMA-376 20.1.9.5 a:avLst): each a:gd written as "val N", by its name. A guide of
// another formula is left out; a shape with none written takes its preset's defaults. And a drawn shape's connection
// sites (20.1.9.10 a:cxnLst), filled paths (20.1.9.15 a:path) and text area (20.1.9.22 a:rect), with its guides.
import type { GuideForm } from "../connect/guides.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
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

/** a:custGeom's a:cxnLst, each site's angle, x and y as written. */
function sitesOf(t: XmlTokens, geom: number): [string, string, string][] {
  const list = kid(t, geom, "cxnLst", A);
  return (list === undefined ? [] : kids(t, list, "cxn", A)).flatMap((c): [string, string, string][] => {
    const pos = kid(t, c, "pos", A);
    const [x, y] = pos === undefined ? [] : [attr(t, pos, "x"), attr(t, pos, "y")];
    return x === undefined || y === undefined ? [] : [[attr(t, c, "ang") ?? "0", x, y]];
  });
}

const STEPS: Readonly<Record<string, string>> = { moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q", arcTo: "A", close: "Z" };

/** a:custGeom's a:pathLst less the paths that fill nothing, each one's steps as the words outline.ts reads. */
function pathsOf(t: XmlTokens, geom: number): { w?: number; h?: number; d: string }[] {
  const list = kid(t, geom, "pathLst", A);
  return (list === undefined ? [] : kids(t, list, "path", A)).flatMap((path) => {
    if (attr(t, path, "fill") === "none") return [];
    const [w, h] = [int(attr(t, path, "w")), int(attr(t, path, "h"))];
    const words = childElements(t, path).flatMap((step) => {
      const own = ["wR", "hR", "stAng", "swAng"].flatMap((n) => attr(t, step, n) ?? []);
      const points = kids(t, step, "pt", A).flatMap((pt) => [attr(t, pt, "x") ?? "0", attr(t, pt, "y") ?? "0"]);
      return [STEPS[localName(tagName(t, step))] ?? "Z", ...own, ...points];
    });
    return [{ ...(w === null ? {} : { w }), ...(h === null ? {} : { h }), d: words.join(" ") }];
  });
}

/** a:custGeom's a:rect as written; nothing where there is none. */
function areaOf(t: XmlTokens, geom: number): readonly [string, string, string, string] | undefined {
  const rect = kid(t, geom, "rect", A);
  const at = (side: string): string => (rect === undefined ? undefined : attr(t, rect, side)) ?? side;
  return rect === undefined ? undefined : [at("l"), at("t"), at("r"), at("b")];
}

/** What a:custGeom says a drawn shape is: its connection sites, filled paths and text area; nothing of one it does not say. */
export function ownFormsOf(t: XmlTokens, spPr: number | undefined): Pick<PieceModel, "ownSites" | "ownPaths" | "ownArea"> {
  const geom = spPr === undefined ? undefined : kid(t, spPr, "custGeom", A);
  if (geom === undefined) return {};
  const gd = ["avLst", "gdLst"].flatMap((name) => {
    const l = kid(t, geom, name, A);
    return l === undefined
      ? []
      : kids(t, l, "gd", A).map((g): [string, string] => [attr(t, g, "name") ?? "", attr(t, g, "fmla") ?? ""]);
  });
  const guides: GuideForm = { gd };
  const [cxn, paths, rect] = [sitesOf(t, geom), pathsOf(t, geom), areaOf(t, geom)];
  return {
    ...(cxn.length === 0 ? {} : { ownSites: { ...guides, cxn } }),
    ownPaths: { ...guides, paths },
    ...(rect === undefined ? {} : { ownArea: { ...guides, rect } }),
  };
}
