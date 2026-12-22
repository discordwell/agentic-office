// Writes three files from presetShapeDefinitions.xml of ECMA-376 Part 1 (in OfficeOpenXML-DrawingMLGeometries.zip of
// the standard's download), each with the adjust values and guide formulas its numbers name and no others:
// engine/service/src/core/connect/presets.generated.json, each preset shape's connection sites,
// engine/service/src/core/fit/outlines.generated.json, the paths each fills, less a shape that fills its whole box, and
// engine/service/src/core/fit/text-areas.generated.json, the area each gives its text, less one that gives its whole box.
//   node scripts/connection-sites.ts <presetShapeDefinitions.xml>
import { readFileSync, writeFileSync } from "node:fs";

interface Guides {
  readonly av?: Record<string, number>;
  readonly gd?: [string, string][];
}
interface Preset extends Guides {
  readonly cxn: [string, string, string][];
}
interface Outline extends Guides {
  readonly paths: { readonly w?: number; readonly h?: number; readonly d: string }[];
}

const attr = (s: string, name: string): string => new RegExp(`\\b${name}="([^"]*)"`, "u").exec(s)?.[1] ?? "";
const inside = (s: string, tag: string): string => new RegExp(`<${tag}\\b[^>]*>([^]*?)</${tag}>`, "u").exec(s)?.[1] ?? "";
const guides = (s: string): [string, string][] =>
  [...s.matchAll(/<gd\b[^>]*>/gu)].map((m) => [attr(m[0], "name"), attr(m[0], "fmla").trim().replace(/\s+/gu, " ")]);

/** The adjusts and guides that the words name, and those that these are made of. */
function guidesFor(xml: string, words: Iterable<string>): Guides {
  const [av, gd] = [new Map(guides(inside(xml, "avLst"))), guides(inside(xml, "gdLst"))];
  const wanted = new Set(words);
  // A guide names only the guides before it, so one pass from the last finds every one the words reach.
  const used = gd.toReversed().filter(([name, formula]) => {
    if (!wanted.has(name)) return false;
    for (const word of formula.split(" ").slice(1)) wanted.add(word);
    return true;
  });
  const adjusts = [...av].flatMap(([name, formula]) =>
    wanted.has(name) ? [[name, Number(formula.replace(/^val /u, ""))] as const] : [],
  );
  return {
    ...(adjusts.length === 0 ? {} : { av: Object.fromEntries(adjusts) }),
    ...(used.length === 0 ? {} : { gd: used.toReversed() }),
  };
}

function presetOf(xml: string): Preset | null {
  const cxn = [...inside(xml, "cxnLst").matchAll(/<cxn\b([^>]*)>\s*<pos\b([^>]*)\/>/gu)].map(
    (m): [string, string, string] => [attr(m[1] ?? "", "ang"), attr(m[2] ?? "", "x"), attr(m[2] ?? "", "y")],
  );
  return cxn.length === 0 ? null : { ...guidesFor(xml, cxn.flat()), cxn };
}

const STEPS: Readonly<Record<string, string>> = { moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q", arcTo: "A", close: "Z" };
const WHOLE = /^M l t L r t L r b L l b Z/u;

/** A path's steps as words: M and L with a point, C and Q with theirs, A with its radii, start and sweep, Z. */
function stepsOf(path: string): string {
  const steps = path.matchAll(/<(moveTo|lnTo|cubicBezTo|quadBezTo|arcTo|close)\b([^>]*?)(?:\/>|>([^]*?)<\/\1>)/gu);
  return [...steps]
    .flatMap(([, name = "", own = "", points = ""]) => [
      STEPS[name] ?? "",
      ...(name === "arcTo" ? ["wR", "hR", "stAng", "swAng"].map((n) => attr(own, n)) : []),
      ...[...points.matchAll(/<pt\b[^>]*>/gu)].flatMap(([pt]) => [attr(pt, "x"), attr(pt, "y")]),
    ])
    .join(" ");
}

/** The paths a shape fills; null for one that fills none, or its whole box. */
function outlineOf(xml: string): Outline | null {
  const paths = [...inside(xml, "pathLst").matchAll(/<path\b([^>]*)>([^]*?)<\/path>/gu)].flatMap(([, own = "", steps = ""]) => {
    if (attr(own, "fill") === "none") return [];
    const [w, h] = [attr(own, "w"), attr(own, "h")];
    return [{ ...(w === "" ? {} : { w: Number(w) }), ...(h === "" ? {} : { h: Number(h) }), d: stepsOf(steps) }];
  });
  if (paths.length === 0 || paths.some((p) => WHOLE.test(p.d))) return null;
  return { ...guidesFor(xml, paths.flatMap((p) => p.d.split(" "))), paths };
}

const SIDES = ["l", "t", "r", "b"];

/** The sides of the area a shape gives its text; null for one that names none, or its whole box. */
function areaOf(xml: string): (Guides & { readonly rect: string[] }) | null {
  const own = /<rect\b[^>]*>/u.exec(xml)?.[0];
  const rect = SIDES.map((side) => (own === undefined ? side : attr(own, side)));
  return rect.join() === SIDES.join() ? null : { ...guidesFor(xml, rect), rect };
}

/** A generated file of the shapes that have one, a line a shape, by name. */
function write(file: string, of: (xml: string) => object | null): void {
  const lines = shapes.flatMap(([name, xml]) => {
    const found = of(xml);
    return found === null ? [] : [`  ${JSON.stringify(name)}: ${JSON.stringify(found)}`];
  });
  writeFileSync(new URL(`../engine/service/src/core/${file}`, import.meta.url), `{\n${lines.join(",\n")}\n}\n`);
}

const source = process.argv[2];
if (source === undefined) throw new Error("usage: node scripts/connection-sites.ts <presetShapeDefinitions.xml>");
const root = inside(readFileSync(source, "utf8"), "presetShapeDefinitons");
// The standard's file gives upDownArrow twice, the second time in upArrow's place, which it leaves out.
const byName = new Map([...root.matchAll(/^ {2}<(\w+)>([^]*?)^ {2}<\/\1>/gmu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
const shapes = [...byName].sort(([a], [b]) => (a < b ? -1 : 1));
write("connect/presets.generated.json", presetOf);
write("fit/outlines.generated.json", outlineOf);
write("fit/text-areas.generated.json", areaOf);
