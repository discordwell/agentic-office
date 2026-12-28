// A table's header words in another colour than the header words of the deck's other tables, dark on a dark fill where
// theirs are light: a script fills the first row and leaves its words as they were.
import type { Finding } from "@agentic-office/service/ao/check";
import { contrast } from "@agentic-office/service/core/checks";
import { showsOn } from "./colours-apart.ts";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { quoted } from "@agentic-office/service/ao/found";
import { nameOf, tablesOf, type TableRead } from "./table-read.ts";

interface Head {
  readonly table: TableRead;
  readonly fill: string;
  readonly ink: string;
}

/** A table's first row, where it is filled in a colour of its own with words in it. */
function headOf(table: TableRead): Head | null {
  const [first, next] = table.rows;
  if (first === undefined || next === undefined || first.fill === null || first.fill === "none" || first.ink === null) return null;
  return first.fill === next.fill || first.words.every((w) => w === "") ? null : { table, fill: first.fill, ink: first.ink };
}

const isDark = (fill: string): boolean => contrast(fill, "FFFFFF") > contrast(fill, "000000") && contrast(fill, "FFFFFF") >= 3;
/** Words this far under what white would have on the same fill are hard to read there. */
const HARD = 3;

const NAMES: Readonly<Record<string, string>> = { FFFFFF: "white", "000000": "black" };
const colour = (rgb: string): string => NAMES[rgb.toUpperCase()] ?? rgb;

const told = ({ ink, like }: { readonly ink: string; readonly like: number }): string =>
  like === 0 ? ", too dark to read well" : `, where the deck's other ${like === 1 ? "table has its" : "tables have theirs"} ${colour(ink)}`;

/** The colour a head's words are to have: that of the deck's other heads on a dark fill, else white; null where its own will do. */
function mended(h: Head, others: readonly Head[]): { readonly ink: string; readonly like: number } | null {
  if (!isDark(h.fill) || !showsOn(h.ink, h.fill)) return null;
  const dark = others.filter((o) => isDark(o.fill));
  const [theirs] = dark;
  const like = theirs !== undefined && dark.every((o) => contrast(o.ink, theirs.ink) < 1.2) && contrast(theirs.ink, h.fill) > contrast(h.ink, h.fill);
  if (like && contrast(theirs.ink, h.ink) >= 3) return { ink: theirs.ink, like: dark.length };
  return contrast(h.ink, h.fill) < HARD && contrast(h.ink, "FFFFFF") > contrast(h.fill, "FFFFFF") ? { ink: "FFFFFF", like: 0 } : null;
}

export function tableHeads({ was, now }: DeckLook): Finding[] {
  const heads = tablesOf(now.deck).flatMap((t) => headOf(t) ?? []);
  if (!heads.some((h) => isDark(h.fill))) return [];
  const old = was === null ? [] : tablesOf(was.deck).flatMap((t) => headOf(t) ?? []);
  return heads.flatMap((h): Finding[] => {
    // The old deck's own way: this head, or one in the same two colours.
    if (old.some((o) => o.ink === h.ink && (o.fill === h.fill || nameOf(o.table) === nameOf(h.table)))) return [];
    const to = mended(h, heads.filter((o) => o !== h));
    if (to === null) return [];
    return [
      {
        ...{ key: `head ${nameOf(h.table)}`, at: `slide ${h.table.slide}`, rank: 2 },
        seen: `the header words of the table ${quoted(nameOf(h.table))} are ${colour(h.ink)} on ${colour(h.fill)}${told(to)}`,
        fix: `Set them ${colour(to.ink)}`,
      },
    ];
  });
}
