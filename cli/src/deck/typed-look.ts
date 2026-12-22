// A look typed round words of a slide as Word's folder writes one, `[words]{colour 808080}`: a slide's lines take none,
// so the change is refused, saying where a colour and a size go, and the signs never stand on the slide.
import { typedLook } from "@agentic-office/contracts/marks";
import type { Change } from "./change.ts";

/** The strings an op writes, or, with `held`, those it expects the file to hold. */
function strings(x: unknown, held: boolean, inHeld = false): string[] {
  if (typeof x === "string") return inHeld === held ? [x] : [];
  if (typeof x !== "object" || x === null) return [];
  return Object.entries(x).flatMap(([k, v]) => strings(v, held, inHeld || k === "expect"));
}

/** Why a change is not written whose words hold a look the file's own do not, or null. */
export function lookWhy(c: Change): string | null {
  const look = strings(c.op, false).flatMap((s) => typedLook(s) ?? [])[0];
  if (look === undefined || strings(c.op, true).some((s) => s.includes(look))) return null;
  return `a slide's words take no look in { }, so ${look} would stand on the slide: write the words alone, set some apart with **…** or *…*, and give a whole piece's words a colour or a size on its line, as \`words 808080 on FFFFFF\` or \`text 14 pt\` (a table's cells, \`cell text\` on its line). To keep the signs as text, write \\[ and \\{`;
}
