// The ticks and answers of a PDF's form that show as another sign or not at all, since their look (/AP) sets them in a
// font that it does not hold: a form that has its viewers draw its fields anew (/NeedAppearances) may have such looks,
// and they are seen once a script turns that off.
import { cut, fieldNames, looksBare, some, type BareLook, type Finding } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

export function bareFonts({ was, now }: PdfLook): Finding[] {
  const bare = looksBare(now);
  if (bare.length === 0) return [];
  const had = new Set((was === null ? [] : looksBare(was)).map((b) => b.field.fullName));
  const nameOf = fieldNames(now.model.form?.fields ?? []);
  const wasAnew = was?.model.form?.needAppearances === true;
  const said = (all: readonly BareLook[], isTick: boolean): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const one = all.length === 1;
    const fonts = some([...new Set(all.map((b) => `/${b.font}`))]);
    const names = some(all.map((b) => `"${cut(nameOf(b.field), 32)}"`));
    const held = `give each drawing (/AP) that font in its own /Resources, under /Font`;
    const signs = [...new Set(all.map((b) => b.sign))];
    const as = signs.length === 1 && first.sign !== null && first.sign !== "" ? `"${first.sign}"` : "a letter or a figure";
    const poppler = "viewers built on Poppler, such as Evince and Okular";
    return [
      {
        key: `${isTick ? "ticks" : "answers"} without font ${all.map((b) => b.field.fullName).join("|")}`,
        at: "the form",
        seen: `${isTick ? (one ? "the tick in" : `${all.length} ticks,`) : one ? "the answer in" : `${all.length} answers,`} ${names}${one ? (isTick ? " shows" : " does") : isTick ? ", show" : ", do"} ${isTick ? `as ${as} in Chrome and not at all in ${poppler}` : `not show in ${poppler}`}: ${one ? "its drawing sets it" : "their drawings set them"} in ${fonts}, which neither the drawing nor its page lists as a font`,
        fix: wasAnew ? `Set /NeedAppearances (/AcroForm) back to true, as the form had it, or ${held}` : `${held.charAt(0).toUpperCase()}${held.slice(1)}`,
        rank: isTick ? 1 : 2,
      },
    ];
  };
  const fresh = bare.filter((b) => !had.has(b.field.fullName));
  return [...said(fresh.filter((b) => b.sign !== null), true), ...said(fresh.filter((b) => b.sign === null), false)];
}
