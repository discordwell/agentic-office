// A print header or footer whose words a change left too small to read: openpyxl takes the last size in a third of it for
// the size of the whole, and a sensitivity label's header ends in a sign of 1 pt.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Words under this many points are not read on paper. */
const READ = 5;
const NAMED = 3;
const TEXTS = [
  ["header", "oddHeader"],
  ["footer", "oddFooter"],
  ["firstHeader", "firstHeader"],
  ["firstFooter", "firstFooter"],
  ["evenHeader", "evenHeader"],
  ["evenFooter", "evenFooter"],
] as const;
export const SIDES = { L: "left", C: "center", R: "right" } as const;
type Side = keyof typeof SIDES;

export interface Words {
  readonly side: Side;
  readonly text: string;
  /** In points; null for the sheet's own size, which no code sets. */
  readonly size: number | null;
}

/** The words of each third of a header with their size, a run for each size. */
export function wordsIn(header: string): Words[] {
  const out: Words[] = [];
  let [side, size]: [Side, number | null] = ["C", null];
  for (const m of header.matchAll(/&([LCR])|&"[^"]*"|&K(?:[0-9A-F]{6}|\d{2}[+-]\d{3})|&(\d{1,3})|&&|&.|[^&]+/giu)) {
    if (m[1] !== undefined) [side, size] = [m[1].toUpperCase() as Side, null];
    else if (m[2] !== undefined) size = Number(m[2]);
    else if (!m[0].startsWith("&")) out.push({ side, size, text: m[0].replace(/_x000d_|\s+/giu, " ").trim() });
  }
  return out.filter((w) => /[\p{L}\d]/u.test(w.text));
}

interface Small extends Words {
  readonly sheet: SheetModel;
  readonly name: (typeof TEXTS)[number][1];
  readonly now: number;
}

/** The headers and footers whose words the change left too small to read, each told once for the sheets that have it. */
export function smallHeads({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const small = [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    TEXTS.flatMap(([which, name]): Small[] => {
      const here = wordsIn(sheet.print.page[which] ?? "");
      return wordsIn(old.print.page[which] ?? "").flatMap((w): Small[] => {
        const size = here.find((n) => n.side === w.side && n.text.includes(w.text))?.size ?? null;
        return size === null || size >= READ || (w.size !== null && w.size < READ) ? [] : [{ ...w, sheet, name, now: size }];
      });
    }),
  );
  return [...Map.groupBy(small, (s) => `${s.name} ${s.side} ${s.text}`)].flatMap(([key, on]): Finding[] => {
    const [first] = on;
    if (first === undefined) return [];
    const { name, side, text, size, now: pt } = first;
    const at = `ws.${name}.${SIDES[side]}`;
    const names = on.slice(0, NAMED).map((s) => `"${s.sheet.name}"`);
    return [{
      key: `small head ${key}`,
      at: `sheet${on.length === 1 ? "" : "s"} ${on.length > NAMED ? `${names.join(", ")} and ${on.length - NAMED} more` : listed(names)}`,
      seen: `the print ${/Header$/u.test(name) ? "header" : "footer"} "${text}" now prints at ${pt} pt, too small to read${size === null ? "" : `, where it printed at ${size} pt`}`,
      fix: `Write its words and its size as they were (openpyxl: ${at}.text = "${text}"${size === null ? `; ${at}.size = None` : `; ${at}.size = ${size}`})`,
      rank: 2,
    }];
  });
}
