// A style's run properties as a format writes them (define.ts): the face and the languages it names replacing the
// style's own, the rest kept, in the schema's order (CT_RPr, ECMA-376 17.3.2; w:lang 17.3.2.20).
import { RPR_ORDER } from "../revisions/write/format.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named } from "../wml/names.ts";
import { elementRange, escapeAttribute } from "../xml/index.ts";
import { themeAttrs } from "./builtins.ts";
import { relabelled } from "./language.ts";
import type { ThemeLink } from "./props.ts";
import { LANGUAGE_SLOTS, type LanguageSlot } from "./slots.ts";

/** A style's face as the file states it: a typeface for every slot, a size in half-points, a colour, bold, italic. */
export interface RunFace {
  readonly font?: string;
  readonly size?: string;
  readonly color?: string;
  /** The colour's theme link (ops/first-look.ts). */
  readonly theme?: ThemeLink;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** Its own languages by w:lang slot: a tag set, or null for one taken off; a slot left out keeps its own. */
  readonly language?: Readonly<Partial<Record<LanguageSlot, string | null>>>;
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A toggle as a style states it: on, or off over a base that may turn it on. */
const toggle = (w: ReturnType<typeof wAt>, local: string, on: boolean): string =>
  on ? `<${w.el(local)}/>` : `<${w.el(local)} ${w.el("val")}="0"/>`;

/** The w:lang `lang` (-1 for none) with `language`'s slots set and taken off; "" when it is left with no slot. */
function langXml(
  n: Named,
  w: ReturnType<typeof wAt>,
  lang: number,
  language: NonNullable<RunFace["language"]>,
): string {
  const set = new Map<LanguageSlot, string>();
  const drop = new Set<LanguageSlot>();
  for (const slot of LANGUAGE_SLOTS) {
    const to = language[slot];
    if (to === null) drop.add(slot);
    else if (to !== undefined) set.set(slot, to);
  }
  if (lang >= 0) return relabelled(n, lang, set, drop);
  const attrs = [...set].map(([slot, tag]) => ` ${w.el(slot)}="${escapeAttribute(tag)}"`);
  return attrs.length === 0 ? "" : `<${w.el("lang")}${attrs.join("")}/>`;
}

/**
 * The w:style `el`'s w:rPr with face `run`: what it names replaced, the rest kept, in schema order; "" when nothing is
 * left in it.
 */
export function runXml(n: Named, el: number, run: RunFace): string {
  const w = wAt(n.t, el);
  const rPr = child(n, el, "w:rPr");
  const gone = new Set([
    ...(run.font === undefined ? [] : ["w:rFonts"]),
    ...(run.size === undefined ? [] : ["w:sz", "w:szCs"]),
    ...(run.color === undefined ? [] : ["w:color"]),
    ...(run.bold === undefined ? [] : ["w:b", "w:bCs"]),
    ...(run.italic === undefined ? [] : ["w:i", "w:iCs"]),
    ...(run.language === undefined ? [] : ["w:lang"]),
  ]);
  const kept = (rPr < 0 ? [] : children(n, rPr))
    .filter((c) => !gone.has(n.name[c] ?? ""))
    .map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));
  const font = run.font === undefined ? "" : escapeAttribute(run.font);
  const slots = ["ascii", "hAnsi", "eastAsia", "cs"].map((s) => `${w.el(s)}="${font}"`).join(" ");
  const size = (local: string): string => `<${w.el(local)} ${w.el("val")}="${run.size ?? ""}"/>`;
  const lang =
    run.language === undefined
      ? ""
      : langXml(n, w, rPr < 0 ? -1 : child(n, rPr, "w:lang"), run.language);
  const added = [
    ...(run.font === undefined ? [] : [{ name: "w:rFonts", xml: `<${w.el("rFonts")} ${slots}/>` }]),
    ...(run.size === undefined
      ? []
      : [
          { name: "w:sz", xml: size("sz") },
          { name: "w:szCs", xml: size("szCs") },
        ]),
    ...(run.color === undefined
      ? []
      : [
          {
            name: "w:color",
            xml: `<${w.el("color")} ${w.el("val")}="${run.color}"${themeAttrs(w.el, run.theme)}/>`,
          },
        ]),
    ...(run.bold === undefined
      ? []
      : [
          { name: "w:b", xml: toggle(w, "b", run.bold) },
          { name: "w:bCs", xml: toggle(w, "bCs", run.bold) },
        ]),
    ...(run.italic === undefined
      ? []
      : [
          { name: "w:i", xml: toggle(w, "i", run.italic) },
          { name: "w:iCs", xml: toggle(w, "iCs", run.italic) },
        ]),
    ...(lang === "" ? [] : [{ name: "w:lang", xml: lang }]),
  ];
  const rank = (name: string): number => {
    const k = RPR_ORDER.indexOf(name);
    return k < 0 ? RPR_ORDER.length : k;
  };
  const all = [...kept, ...added].sort((a, b) => rank(a.name) - rank(b.name));
  if (all.length === 0) return "";
  return `<${w.el("rPr")}>${all.map((x) => x.xml).join("")}</${w.el("rPr")}>`;
}
