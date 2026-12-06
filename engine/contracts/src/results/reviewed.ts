// The Word card's "Reviewed:" line: what the turn did to others' pending changes, and whose.
import type { ChangeCard } from "../change-card.ts";
import { plural } from "../view/lines.ts";

/** "Reviewed: rejected 1 insertion by Joaquin Arden.": what the turn did to others' pending changes, and whose. */
export function reviewedLine(c: ChangeCard): string {
  const review = c.review ?? [];
  if (review.length === 0) return `Reviewed: ${plural(c.decided, "pending change")} by others.`;
  const groups = new Map<string, number>();
  for (const r of review) {
    const key = `${r.choice === "accept" ? "accepted" : "rejected"}|${r.kind.replaceAll("_", " ")}|${r.author}`;
    groups.set(key, (groups.get(key) ?? 0) + 1);
  }
  const said = [...groups].map(([key, n]) => {
    const [choice, kind, author] = key.split("|");
    return `${choice ?? ""} ${plural(n, kind ?? "change")} by ${author ?? ""}`;
  });
  return `Reviewed: ${said.join("; ")}.`;
}
