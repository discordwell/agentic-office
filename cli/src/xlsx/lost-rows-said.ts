// Cells that show #N/A as the list they look a value up in holds no such value (service/ao/xlsx lost-rows.ts), in the
// words that hand them over: where a save took its row out and one of the same name stayed, the key of that one.
import { z } from "zod";
import type { LostRow } from "@agentic-office/service/ao/xlsx";
import type { StillFault } from "../still-faults.ts";
import type { Where } from "./where.ts";

/** A cell in error, by its address, and the row it looks up. */
export interface Lost extends LostRow {
  readonly at: string;
}
const LostSchema = z.array(
  z.object({
    ...{ at: z.string(), sheet: z.string(), cell: z.string(), key: z.string(), list: z.string(), cells: z.string() },
    row: z.nullable(z.string()),
    stays: z.nullable(z.object({ key: z.string(), row: z.string() })),
  }),
);

/** As the record of the file's faults keeps them. */
export const keptLost = (all: readonly Lost[]): string => JSON.stringify(all);
export function lostIn(kept: string): readonly Lost[] {
  try {
    return LostSchema.parse(JSON.parse(kept));
  } catch {
    return [];
  }
}

/** Keys said one by one, and cells of one key. */
const KEYS = 5;
const CELLS = 3;
const some = (cells: readonly string[]): string => {
  const each = [...new Set(cells)];
  return `${each.slice(0, CELLS).join(", ")}${each.length > CELLS ? ` and ${each.length - CELLS} more` : ""}`;
};

/** What to write for each key, those with a row that stayed first. */
function keysSaid(all: readonly Lost[], where: Where): string {
  const by = [...Map.groupBy(all, (l) => `${l.sheet} ${l.key}`).values()];
  const [stay, gone] = [by.filter((g) => g[0]?.stays != null), by.filter((g) => g[0]?.stays == null)];
  const more = (n: number): string => (n > KEYS ? ` and so for ${n - KEYS} more` : "");
  const cells = (g: readonly Lost[]): string => some(g.map((l) => l.cell));
  const written = stay.slice(0, KEYS).map((g) => `${g[0]?.stays?.key ?? ""} for ${g[0]?.key ?? ""} in ${cells(g)} ("${g[0]?.stays?.row ?? ""}" stayed)`);
  const without = gone.slice(0, KEYS).map((g) => `${g[0]?.key ?? ""} in ${cells(g)} ("${g[0]?.row ?? ""}")`);
  const [one] = all;
  return [
    ...(written.length === 0 ? [] : [`${where.sheet(one?.sheet ?? "")}write ${written.join(", ")}${more(stay.length)}`]),
    ...(without.length === 0
      ? []
      : [
          `${written.length === 0 ? "No row of that name stayed" : "No row of the name stayed"} for ${without.join(", ")}${more(gone.length)}: put the row back, or have the formula show words there, as =IFNA(…, "not on the list")`,
        ]),
  ].join(". ");
}

/** Those whose keys the list never held. */
function strangers(all: readonly Lost[], where: Where): string {
  const [one] = all;
  const by = [...Map.groupBy(all, (l) => `${l.sheet} ${l.key}`).values()];
  const keys = by.slice(0, KEYS).map((g) => `${g[0]?.key ?? ""} in ${some(g.map((l) => l.cell))}`);
  const more = by.length > KEYS ? ` and ${by.length - KEYS} more` : "";
  return `${where.sheet(one?.sheet ?? "")}write what ${one?.cells ?? ""} of ${where.list(one?.list ?? "")} holds in place of ${keys.join(", ")}${more}, or add the row there`;
}

/** `sheet`: the name of the sheet of the cells in error; `error`: what they show. */
export function lostSaid(all: readonly Lost[], sheet: string, error: string, where: Where): Pick<StillFault, "at" | "seen" | "fix"> {
  const one = all.length === 1;
  const lists = [...new Set(all.map((l) => `"${l.list}"`))].join(" and ");
  const never = all.every((l) => l.row === null);
  const why = never
    ? `what ${one ? "it looks" : "they look"} up is not in sheet ${lists}`
    : `${where.by} took the ${one ? "row it looks up" : "rows they look up"} out of sheet ${lists}`;
  return {
    at: `sheet "${sheet}", ${some(all.map((l) => l.at))}`,
    seen: `${one ? "shows" : "show"} ${error} in place of a value, as ${why}`,
    fix: never ? strangers(all, where) : keysSaid(all, where),
  };
}
