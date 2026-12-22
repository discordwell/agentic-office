// The colours a file's first chart draws its series in, or a pie its slices, as RRGGBB through the file's own theme, and
// a file whose theme has other accents.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { drawColor } from "@agentic-office/service/core/pml";
import { chartXmlOf } from "./chart-xml.ts";

/** The file's first theme part, with its text; "" for a file with no theme. */
function themeOf(file: string) {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation", "spreadsheet"]);
  if (!o.ok) throw new Error("the file does not open");
  const part = packageParts(o.doc).map((p) => p.name).filter((n) => /\/theme\/theme\d+\.xml$/u.test(n)).sort()[0];
  const x = part === undefined ? undefined : partXml(o.doc, part);
  return { doc: o.doc, part, text: x?.ok === true ? x.xml.text : "" };
}

/** The file with these six colours for its theme's accents. */
export function withAccents(file: string, accents: readonly string[]): void {
  const { doc, part, text } = themeOf(file);
  const now = accents.reduce(
    (t, rgb, k) => t.replace(new RegExp(`(<a:accent${k + 1}>).*?(</a:accent${k + 1}>)`, "su"), `$1<a:srgbClr val="${rgb}"/>$2`),
    text,
  );
  const r = part === undefined ? null : replaceParts(doc, [{ part, text: now }]);
  if (r?.ok !== true) throw new Error("the theme was not replaced");
  writeFileSync(file, savePackage(r.doc));
}

const MAP = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2", accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6", hlink: "hlink", folHlink: "folHlink" } as const;

function drawn(xml: string, theme: Record<string, string>): string {
  const m = /<a:solidFill><a:(?:schemeClr|srgbClr) val="(\w+)"(?:\/>|>(.*?)<\/a:schemeClr>)/su.exec(xml);
  if (m === null) throw new Error(`no colour in ${xml.slice(0, 200)}`);
  const mods = [...(m[2] ?? "").matchAll(/<a:(\w+) val="(\d+)"/gu)].map((x) => `${x[1] ?? ""}=${x[2] ?? ""}`);
  const named = m[1] ?? "";
  const colour = /^[0-9A-F]{6}$/u.test(named) ? { rgb: named, mods } : { slot: named as "accent1", mods };
  return drawColor(colour, { theme: theme as never, map: MAP }).rgb;
}

/** Each series' colour, in the order of the part, or each slice's of a pie. */
export function coloursDrawn(file: string): string[] {
  const theme = Object.fromEntries(
    [...themeOf(file).text.matchAll(/<a:(dk1|lt1|dk2|lt2|accent\d|hlink|folHlink)>.*?(?:lastClr|srgbClr val)="(\w{6})"/gsu)].map((m) => [m[1] ?? "", m[2] ?? ""]),
  );
  const xml = chartXmlOf(file);
  const each = xml.includes("<c:pieChart>") ? /<c:dPt>.*?<\/c:dPt>/gsu : /<c:ser>.*?<\/c:ser>/gsu;
  return [...xml.matchAll(each)].map(([s]) => drawn(s, theme));
}

/** The least distance of two colours of the list, in red, green and blue: 0 for one colour twice. */
export function nearest(colours: readonly string[]): number {
  const rgb = (c: string): number[] => [0, 2, 4].map((k) => Number.parseInt(c.slice(k, k + 2), 16));
  const gap = (a: string, b: string): number => Math.hypot(...rgb(a).map((v, k) => v - (rgb(b)[k] ?? 0)));
  return Math.min(...colours.flatMap((a, i) => colours.slice(0, i).map((b) => gap(a, b))));
}
