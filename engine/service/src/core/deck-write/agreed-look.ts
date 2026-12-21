// What the lines of a placeholder's body state alike for their words: the size, weight, slant, colour and typeface every
// run of every worded paragraph at one level gives with the same value. A line added at that level states it too, as
// Enter at the end of any of them would give.
import { A } from "../pml/xml.ts";
import { attrOf, FILLS, RPR_ATTRS, RPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import type { Item } from "./para.ts";

const ATTRS: readonly string[] = ["sz", "b", "i"];
/** The children compared, one of each: the words' fill, and their typeface for each script. */
const KIDS: readonly (readonly string[])[] = [FILLS, ["latin"], ["ea"], ["cs"]];

/** `own` with only the values `other` states alike. */
function alike(own: El, other: El | null): El {
  let out = own;
  for (const name of ATTRS)
    if (other === null || attrOf(own, name) !== attrOf(other, name)) out = withAttr(out, name, null, RPR_ATTRS);
  for (const locals of KIDS) {
    const kidOf = (el: El | null): string | undefined =>
      el?.kids.find((k) => k.ns === A && locals.includes(k.local))?.xml;
    if (kidOf(own) !== kidOf(other)) out = withKid(out, locals, A, null, RPR_KIDS);
  }
  return out;
}

/** Only what is compared of a run's a:rPr. */
function compared(rPr: El): El {
  const locals = KIDS.flat();
  return {
    ...rPr,
    attrs: rPr.attrs.filter(([n]) => ATTRS.includes(n)),
    kids: rPr.kids.filter((k) => k.ns === A && locals.includes(k.local)),
  };
}

/** What every run of the lines states alike, as an a:rPr; null where that is nothing. */
export function agreedLook(items: readonly Item[]): El | null {
  const [first, ...rest] = items.flatMap((x) => (x.kind === "run" ? [x.rPr] : []));
  if (first === undefined || first === null) return null;
  const agreed = rest.reduce<El>(alike, compared(first));
  return agreed.attrs.length + agreed.kids.length === 0 ? null : agreed;
}
