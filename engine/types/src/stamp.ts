// Which tracked changes a turn writes over as its own (TurnStamp).
import type { TurnStamp } from "./ids.ts";

/**
 * A change by the turn's author with the turn's date, or with the date of one of its session's earlier own turns; any
 * change by the author when the stamp counts by author (TurnStamp.byAuthor).
 */
export function ownStamp(
  stamp: TurnStamp,
  author: string | null | undefined,
  date: string | null | undefined,
): boolean {
  if (author !== stamp.author) return false;
  if (stamp.byAuthor === true) return true;
  if (date === null || date === undefined) return false;
  return date === stamp.date || (stamp.earlier?.includes(date) ?? false);
}
