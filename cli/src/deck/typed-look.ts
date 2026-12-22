// A look typed round words of a slide as Word's folder writes one, `[words]{colour 808080}`, or before them, `[bold 40 pt]
// words`: a slide's lines take none, so the change is refused, saying where a colour and a size go, and the signs never
// stand on the slide.
import { typedLook } from "@agentic-office/contracts/marks";
import { bracketedLook } from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";

/** The strings an op writes, or, with `held`, those it expects the file to hold. */
function strings(x: unknown, held: boolean, inHeld = false): string[] {
  if (typeof x === "string") return inHeld === held ? [x] : [];
  if (typeof x !== "object" || x === null) return [];
  return Object.entries(x).flatMap(([k, v]) => strings(v, held, inHeld || k === "expect"));
}

const SIGNS: Readonly<Record<string, string>> = { bold: "**…**", italic: "*…*" };

/** Why a [ ] of look words before a paragraph's words is not written, and what sets each of them. */
function ledWhy(typed: string, facts: readonly string[]): string {
  const signs = facts.flatMap((f) => SIGNS[f] ?? []);
  const own = facts.filter((f) => SIGNS[f] === undefined).map((f) => `\`${f}\``);
  const ways = [
    ...(signs.length === 0 ? [] : [`its words between ${signs.map((s) => `\`${s}\``).join(" and ")}`]),
    ...(own.length === 0 ? [] : [`${own.join(" and ")} on the line of its piece, for all its words`]),
  ];
  return `a slide's paragraph takes no look in [ ], so ${typed} would stand on the slide: write ${ways.join(", and ")}. To keep the signs as text, write \\[`;
}

/** Why a change is not written whose words hold a look the file's own do not, or null. */
export function lookWhy(c: Change): string | null {
  const held = strings(c.op, true);
  const led = strings(c.op, false).flatMap((s) => bracketedLook(s) ?? [])[0];
  if (led !== undefined && !held.some((s) => s.includes(led.typed))) return ledWhy(led.typed, led.facts);
  const look = strings(c.op, false).flatMap((s) => typedLook(s) ?? [])[0];
  if (look === undefined || held.some((s) => s.includes(look))) return null;
  return `a slide's words take no look in { }, so ${look} would stand on the slide: write the words alone, set some apart with **…** or *…*, and give a whole piece's words a colour or a size on its line, as \`words RRGGBB\` or \`text N pt\` (a table's cells, \`cell text\` on its line). To keep the signs as text, write \\[ and \\{`;
}
