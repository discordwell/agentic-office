// A run's w:rFonts as a format leaves it (ECMA-376 Part 1, 17.3.2.26): the slots that draw the letters it formats hold
// the typeface asked, their theme fonts off, which would win over a name in Word; every other slot and the hint stay.
import { FONT_SLOTS, THEME_ATTRS, type FontSlot } from "../../styles/props.ts";
import { slotsAsked, withAlong, type FontsAsked } from "../../styles/run-fonts.ts";
import { escapeAttribute } from "../../xml/index.ts";
import type { wAt } from "./xml.ts";

type W = ReturnType<typeof wAt>;
type Items = readonly { readonly name: string; readonly xml: string }[];

const ATTRIBUTE = /\s([^\s=/>]+)=(?:"([^"]*)"|'([^']*)')/gu;
const isOn = (items: Items, name: string): boolean => {
  const xml = items.find((x) => x.name === name)?.xml;
  return xml !== undefined && !/=(?:"|')(?:0|false|off)(?:"|')/u.test(xml);
};

/** The attributes w:rFonts states among `items`, by local name: each as written, and its value. */
const statedIn = (items: Items): ReadonlyMap<string, { readonly text: string; readonly raw: string }> =>
  new Map(
    [...(items.find((x) => x.name === "w:rFonts")?.xml ?? "").matchAll(ATTRIBUTE)].map((m) => [
      (m[1] ?? "").replace(/^.*:/u, ""),
      { text: m[0], raw: m[2] ?? m[3] ?? "" },
    ]),
  );

/** `items` with w:rFonts holding what `asked` sets for a run of words `text`; none left where no slot or hint is. */
export function withFonts(
  w: W,
  items: Items,
  asked: FontsAsked,
  text: string | null,
): { readonly name: string; readonly xml: string }[] {
  const own = statedIn(items);
  const complex = isOn(items, "w:cs") || isOn(items, "w:rtl");
  const hinted = own.get("hint")?.raw === "eastAsia" ? ({ hint: "eastAsia" } as const) : {};
  const words = text === null ? null : { text, props: { ...hinted, ...(complex ? { complex } : {}) } };
  const held = (slot: FontSlot): string | undefined => {
    const theme = own.get(THEME_ATTRS[slot])?.raw;
    return theme === undefined ? own.get(slot)?.raw : `theme ${theme}`;
  };
  const drawn = slotsAsked(asked, words);
  // One script's typeface asked by its name is that script's alone.
  const set = asked.fonts === undefined ? withAlong(drawn, held) : drawn;
  return withSlots(w, items, set);
}

/** `items` with these slots of w:rFonts set, each with its typeface, or with null taken off, a theme's with it. */
export function withSlots(
  w: W,
  items: Items,
  set: ReadonlyMap<FontSlot, string | null>,
): { readonly name: string; readonly xml: string }[] {
  const own = statedIn(items);
  const slots = FONT_SLOTS.flatMap((slot) => {
    const to = set.get(slot);
    if (typeof to === "string") return [` ${w.el(slot)}="${escapeAttribute(to)}"`];
    return to === null ? [] : [own.get(slot)?.text ?? "", own.get(THEME_ATTRS[slot])?.text ?? ""];
  });
  const named = new Set<string>(FONT_SLOTS.flatMap((s) => [s, THEME_ATTRS[s]]));
  const other = [...own].filter(([name]) => !named.has(name)).map(([, a]) => a.text);
  const all = [...slots, ...other].join("");
  const rest = items.filter((x) => x.name !== "w:rFonts");
  return all === "" ? rest : [...rest, { name: "w:rFonts", xml: `<${w.el("rFonts")}${all}/>` }];
}
