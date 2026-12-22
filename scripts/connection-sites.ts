// Writes engine/service/src/core/connect/presets.generated.json: each preset shape's connection sites, with the
// adjust values and guide formulas they name and no others, from presetShapeDefinitions.xml of ECMA-376 Part 1 (in
// OfficeOpenXML-DrawingMLGeometries.zip of the standard's download).
//   node scripts/connection-sites.ts <presetShapeDefinitions.xml>
import { readFileSync, writeFileSync } from "node:fs";

interface Preset {
  readonly av?: Record<string, number>;
  readonly gd?: [string, string][];
  readonly cxn: [string, string, string][];
}

const attr = (s: string, name: string): string => new RegExp(`\\b${name}="([^"]*)"`, "u").exec(s)?.[1] ?? "";
const inside = (s: string, tag: string): string => new RegExp(`<${tag}\\b[^>]*>([^]*?)</${tag}>`, "u").exec(s)?.[1] ?? "";
const guides = (s: string): [string, string][] =>
  [...s.matchAll(/<gd\b[^>]*>/gu)].map((m) => [attr(m[0], "name"), attr(m[0], "fmla").trim().replace(/\s+/gu, " ")]);

function presetOf(xml: string): Preset | null {
  const cxn = [...inside(xml, "cxnLst").matchAll(/<cxn\b([^>]*)>\s*<pos\b([^>]*)\/>/gu)].map(
    (m): [string, string, string] => [attr(m[1] ?? "", "ang"), attr(m[2] ?? "", "x"), attr(m[2] ?? "", "y")],
  );
  if (cxn.length === 0) return null;
  const [av, gd] = [new Map(guides(inside(xml, "avLst"))), guides(inside(xml, "gdLst"))];
  const wanted = new Set(cxn.flat());
  // A guide names only the guides before it, so one pass from the last finds every one the sites reach.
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
    cxn,
  };
}

const source = process.argv[2];
if (source === undefined) throw new Error("usage: node scripts/connection-sites.ts <presetShapeDefinitions.xml>");
const root = inside(readFileSync(source, "utf8"), "presetShapeDefinitons");
const out: Record<string, Preset> = {};
for (const m of root.matchAll(/^ {2}<(\w+)>([^]*?)^ {2}<\/\1>/gmu)) {
  const preset = presetOf(m[2] ?? "");
  if (preset !== null) out[m[1] ?? ""] = preset;
}
const lines = Object.keys(out)
  .sort()
  .map((k) => `  ${JSON.stringify(k)}: ${JSON.stringify(out[k])}`);
writeFileSync(
  new URL("../engine/service/src/core/connect/presets.generated.json", import.meta.url),
  `{\n${lines.join(",\n")}\n}\n`,
);
