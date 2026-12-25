// A sheet that a change put into a workbook and that prints without the words its other sheets have at the head or the
// foot of each page: "OFFICIAL", as a sensitivity label writes it on every sheet, or the name of who sends it. A script's
// new sheet has no header, and openpyxl's copy_worksheet leaves it behind.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { listed } from "./book-places.ts";
import { SIDES, wordsIn, type Words } from "./book-small-heads.ts";
import type { BookLook } from "./parts.ts";

/** Words that say who may read a page. */
const MARK =
  /\b(?:un)?classified\b|\bclassifi[ée]e?\b|\bofficial(?:[ -]sensitive)?\b|\bconfidential(?:it[yé])?\b|\bconfidentiel(?:le)?\b|\brestricted\b|\btop secret\b|\bsecret\b|\bproprietary\b|\binternal (?:use|only)\b|\bprivate and\b|\bvertraulich\b|\bnur für den dienstgebrauch\b/iu;
const HEADS = [
  ["header", "oddHeader"],
  ["footer", "oddFooter"],
] as const;
type Head = (typeof HEADS)[number][0];

interface Line extends Words {
  readonly on: Head;
}
const linesOf = (s: SheetModel): Line[] => HEADS.flatMap(([on]) => wordsIn(s.print.page[on] ?? "").map((w) => ({ ...w, on })));
const isShown = (s: SheetModel): boolean => s.kind === "worksheet" && s.state === "visible" && s.cells.rowNumbers().length > 0;

export function unmarkedSheets({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const kept = [...sheetsNow(was.model, now.model)].filter(([, to]) => isShown(to));
  const put = now.model.sheets.filter((s) => isShown(s) && ![...sheetsNow(was.model, now.model)].some(([, to]) => to === s));
  if (put.length === 0 || kept.length === 0) return [];
  const all = [...Map.groupBy(kept.flatMap(([old]) => linesOf(old).map((l) => ({ ...l, name: old.name }))), (l) => `${l.on} ${l.text}`).values()];
  // A mark is meant for every page; other words are where each of several sheets has them, but for the "Page" before a number.
  const due = all.flatMap((ls) => {
    const [first] = ls;
    const on = new Set(ls.map((l) => l.name));
    const isDue = first !== undefined && (MARK.test(first.text) ? on.size * 2 >= kept.length : /\p{L}\s+\S*\p{L}/u.test(first.text) && kept.length > 1 && on.size === kept.length);
    return isDue ? [{ ...first, sheets: [...on] }] : [];
  });
  return due.flatMap((d): Finding[] => {
    const without = put.filter((s) => !linesOf(s).some((l) => l.text.includes(d.text)));
    if (without.length === 0) return [];
    const [name = ""] = d.sheets;
    const at = `ws.${d.on === "header" ? "oddHeader" : "oddFooter"}.${SIDES[d.side]}`;
    const [print, it] = without.length === 1 ? ["it prints", "it"] : ["they print", "them"];
    return [
      {
        key: `unmarked sheets ${d.on} ${d.text}`,
        at: `${without.length === 1 ? "sheet" : "sheets"} ${listed(without.map((s) => `"${s.name}"`))}`,
        seen: `${print} without "${d.text}", which stands in the print ${d.on} of ${kept.length === 1 ? `"${name}"` : d.sheets.length === kept.length ? "every other sheet" : `${d.sheets.length} of the ${kept.length} other sheets`}`,
        fix: `Give ${it} that ${d.on} too (openpyxl: ${at}.text = "${d.text}"${d.size === null ? "" : `; ${at}.size = ${d.size}`})`,
        rank: MARK.test(d.text) ? 2 : 3,
      },
    ];
  });
}
