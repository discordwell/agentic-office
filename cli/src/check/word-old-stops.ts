// Tab stops that a change of a Word file's paper or margins left at the edge of the text as it was.
import { cut, listed, oldStops, type Finding, type OldStop } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const ALIGN: Readonly<Record<OldStop["align"], string>> = { right: "right", center: "centre" };
const inches = (twips: number): string => `${(Math.abs(twips) / 1440).toFixed(2)} in`;

/** "the footer", "the header, the footer and 12 lines of the text". */
function placeOf(stops: readonly OldStop[]): string {
  const lines = [...new Set(stops.filter((s) => s.on === "text").map((s) => s.said))];
  const text = lines.length === 0 ? [] : [lines.length === 1 ? `the line "${cut(lines[0] ?? "", 40)}"` : `${lines.length} lines of the text ("${cut(lines[0] ?? "", 40)}" the first)`];
  return listed([...(["header", "footer"] as const).filter((on) => stops.some((s) => s.on === on)).map((on) => `the ${on}`), ...text]);
}

export function oldStopFindings({ was, now }: WordLook): Finding[] {
  const all = was === null ? [] : oldStops(was, now);
  return [...Map.groupBy(all, (s) => s.text)].flatMap(([text, stops]): Finding[] => {
    const first = stops.find((s) => s.align === "right") ?? stops[0];
    if (first === undefined) return [];
    const off = first.to - first.pos;
    const [stood, place] = first.align === "right" ? ["where the text ended", `ends ${inches(off)} ${off > 0 ? "short of" : "past"} the right margin`] : ["the middle of the text", `is ${inches(off)} off the middle`];
    const each = [...Map.groupBy(stops, (s) => `${s.align} ${s.pos} ${s.to}`).values()].flatMap((same): string[] => {
      const [s] = same;
      const own = same.filter((x) => x.style === null).length;
      const styles = [...new Set(same.flatMap((x) => (x.style === null ? [] : [`in the style "${x.style}"`])))];
      const where = [...styles, ...(own === 0 ? [] : [own === 1 ? "on the line itself" : "on the lines themselves"])];
      return s === undefined ? [] : [`the ${ALIGN[s.align]} one from ${s.pos} to ${s.to} (${listed(where)})`];
    });
    return [
      {
        key: `old stops ${text}`,
        at: placeOf(stops),
        seen: `the ${ALIGN[first.align]} tab stop still stands at ${first.pos}, ${stood} on the page as it was, and the text is ${text} wide now, in twentieths of a point: what stands at it ${place}`,
        fix: `Set w:pos: ${listed(each)}`,
        rank: 2,
      },
    ];
  });
}
