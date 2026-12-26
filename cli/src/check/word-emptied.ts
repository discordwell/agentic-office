// Paragraphs and table rows whose words a tracked change strikes out or puts in, and not themselves: an empty one stays
// when the change is accepted, or turned down.
import { cut, emptied, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const STAYS = { paragraph: "line", item: "item of the list", row: "row" } as const;

export function emptiedFindings({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  return [...Map.groupBy(emptied(was, now), (e) => `${e.settled} ${e.what}`).values()].flatMap((found): Finding[] => {
    const [first] = found;
    if (first === undefined) return [];
    const { what, settled } = first;
    const [one, struck, isRow] = [found.length === 1, settled === "accepted", what === "row"];
    const [its, stay] = one ? ["its", `an empty ${STAYS[what]} stays`] : ["their", `${found.length} empty ${STAYS[what].replace(/^\w+/u, "$&s")} stay`];
    const itself = isRow ? (one ? "the row itself is not" : "the rows themselves are not") : `${its} paragraph${one ? "'s end is" : "s' ends are"} not`;
    const mark = `<w:${struck ? "del" : "ins"} w:id="…" w:author="…" w:date="…"/>`;
    return [
      {
        key: `emptied ${settled} ${what}`,
        at: `the ${isRow ? "row" : "paragraph"} "${cut(first.words, 60)}"${one ? "" : ` and ${found.length - 1} more`}`,
        seen: `${its} words are ${struck ? "struck out" : "put in"} as a tracked change and ${itself}, so ${stay} ${struck ? "once the change is accepted" : "if the change is turned down"}`,
        fix: `${struck ? "Strike" : "Mark"} ${isRow ? (one ? "the row" : "each row") : one ? "the end" : "each end"} ${struck ? "too" : "as put in too"}: ${isRow ? `${mark} at the end of its w:trPr` : `<w:rPr>${mark}</w:rPr> at the end of its w:pPr`}`,
        rank: struck ? 1 : 2,
      },
    ];
  });
}
