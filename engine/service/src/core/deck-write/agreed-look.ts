// What the lines of a placeholder's body state alike: for their words, the size, weight, slant, capitals, colour and typeface every
// run of every worded paragraph at one level gives with the same value, and for themselves the alignment and the spacing
// every such paragraph gives. A line added at that level states them too, as Enter at the end of any of them would give.
import { A } from "../pml/xml.ts";
import { attrOf, FILLS, newEl, PPR_ATTRS, PPR_KIDS, RPR_ATTRS, RPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import { onRuns, type Item, type Para } from "./para.ts";

const ATTRS: readonly string[] = ["sz", "b", "i", "cap"];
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

const SPACING = ["lnSpc", "spcBef", "spcAft"] as const;

/** The alignment and spacing every one of the lines states alike, as an a:pPr; null where that is nothing. */
function agreedSetting(lines: readonly Para[]): El | null {
  const [first, ...rest] = lines;
  const own = first?.pPr ?? null;
  if (first === undefined || own === null) return null;
  const kidOf = (el: El | null, local: string): string | undefined =>
    el?.kids.find((k) => k.ns === A && k.local === local)?.xml;
  const algn = attrOf(own, "algn");
  const start = newEl(`${first.pfx}pPr`);
  const aligned =
    algn !== undefined && rest.every((p) => p.pPr !== null && attrOf(p.pPr, "algn") === algn)
      ? withAttr(start, "algn", algn, PPR_ATTRS)
      : start;
  const out = SPACING.reduce<El>((el, local) => {
    const xml = kidOf(own, local);
    const same = xml !== undefined && rest.every((p) => kidOf(p.pPr, local) === xml);
    return same ? withKid(el, [local], A, { local, xml }, PPR_KIDS) : el;
  }, aligned);
  return out.attrs.length + out.kids.length === 0 ? null : out;
}

/** What lines of one level state alike, as the a:pPr and a:rPr of a new line; null where that is nothing. */
export interface Agreed {
  readonly pPr: El | null;
  readonly rPr: El | null;
}

export function agreedOf(lines: readonly Para[]): Agreed | null {
  const each = lines.map(onRuns);
  const rPr = agreedLook(each.flatMap((p) => p.items));
  const pPr = agreedSetting(each.filter((p) => p.items.some((x) => x.kind === "run")));
  return rPr === null && pPr === null ? null : { pPr, rPr };
}

/** What every run of the lines states alike, as an a:rPr; null where that is nothing. */
function agreedLook(items: readonly Item[]): El | null {
  const [first, ...rest] = items.flatMap((x) => (x.kind === "run" ? [x.rPr] : []));
  if (first === undefined || first === null) return null;
  const agreed = rest.reduce<El>(alike, compared(first));
  return agreed.attrs.length + agreed.kids.length === 0 ? null : agreed;
}
