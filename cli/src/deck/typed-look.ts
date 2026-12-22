// A look typed round words of a slide as Word's folder writes one, `[words]{colour 808080}`, or beside them, `[bold 40 pt]
// words`: a slide's lines take none, so the change is refused, saying where a colour and a size go, and the signs never
// stand on the slide. One added after a line's words as on a piece's line, `words · 24 pt`, may be words, as on a slide
// of type sizes: it is written, and the receipt says where a look goes. Bold and italic alone are marks (line-looks.ts).
import { typedLook } from "@agentic-office/contracts/marks";
import { bracketedLook, looksAfter } from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import type { Sent } from "./send.ts";

/** The strings an op writes, or, with `held`, those it expects the file to hold. */
function strings(x: unknown, held: boolean, inHeld = false): string[] {
  if (typeof x === "string") return inHeld === held ? [x] : [];
  if (typeof x !== "object" || x === null) return [];
  return Object.entries(x).flatMap(([k, v]) => strings(v, held, inHeld || k === "expect"));
}

const SIGNS: Readonly<Record<string, string>> = { bold: "**…**", italic: "*…*", underlined: "<u>…</u>", "struck through": "~~…~~" };

/** What sets each of these looks of a line's words. */
function waysOf(facts: readonly string[]): string {
  const signs = facts.flatMap((f) => SIGNS[f] ?? []);
  const own = facts.filter((f) => SIGNS[f] === undefined).map((f) => `\`${f}\``);
  const ways = [
    ...(signs.length === 0 ? [] : [`its words between ${signs.map((s) => `\`${s}\``).join(" and ")}`]),
    ...(own.length === 0 ? [] : [`${own.join(" and ")} on the line of its piece, for all its words`]),
  ];
  return ways.join(", and ");
}

/** What the receipt says of a look added after the words a line had, which stay, ` · 24 pt`; null where there is none. */
function addedSaid(op: Change["op"]): string | null {
  const { expect, replace } = op;
  if (typeof expect !== "string" || expect === "" || typeof replace !== "string" || !replace.startsWith(`${expect} · `)) return null;
  const typed = replace.slice(expect.length + 3);
  const facts = looksAfter(typed);
  return facts === null ? null : `\`· ${typed}\` stands there as words. For a look, take it out and write ${waysOf(facts)}; for one cell of a table, \`cell fills\` or \`cell text\` on the table's line`;
}

/** The written changes, each that adds a look after a line's words saying that it stands as words. */
export const withLooks = (sent: Sent): Sent => ({
  ...sent,
  written: sent.written.map((c) => {
    const then = addedSaid(c.op);
    return then === null ? c : { ...c, then: c.then === undefined ? then : `${c.then}; ${then}` };
  }),
});

/** Why a change is not written whose words hold a look the file's own do not, or null. */
export function lookWhy(c: Change): string | null {
  const held = strings(c.op, true);
  const led = strings(c.op, false).flatMap((s) => bracketedLook(s) ?? [])[0];
  if (led !== undefined && !held.some((s) => s.includes(led.typed))) {
    return `a slide's paragraph takes no look in [ ], so ${led.typed} would stand on the slide: write ${waysOf(led.facts)}. To keep the signs as text, write \\[`;
  }
  const look = strings(c.op, false).flatMap((s) => typedLook(s) ?? [])[0];
  if (look === undefined || held.some((s) => s.includes(look))) return null;
  return `a slide's words take no look in { }, so ${look} would stand on the slide: write the words alone, set some apart with **…** or *…*, and give a whole piece's words a colour or a size on its line, as \`words RRGGBB\` or \`text N pt\` (a table's cells, \`cell text\` on its line). To keep the signs as text, write \\[ and \\{`;
}
