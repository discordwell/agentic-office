// The charts a save gave value labels that print over each other in their boxes, at 8 points too: each with the box that
// gives them room, unless the save itself gave it that much.
import { crowdedChart } from "@agentic-office/service/core/deck-write";
import type { Layout } from "@agentic-office/deck/folder";
import type { Sent } from "@agentic-office/deck/send";

/** Where a piece's line stands in the layout, with its size in inches; null for a piece it does not hold. */
function lineOf(layout: Layout, anchor: string): { readonly at: string; readonly w: number; readonly h: number } | null {
  for (const s of layout.base.slides) {
    const lines = (layout.files.get(s.file)?.text ?? "").split("\n");
    const k = lines.findIndex((l) => l.startsWith(`{${anchor}} `));
    const m = / w ([\d.]+) h ([\d.]+)/u.exec(lines[k] ?? "");
    if (m !== null) return { at: `${s.file} line ${k + 1}`, w: Number(m[1]), h: Number(m[2]) };
  }
  return null;
}

export function crowdedLines(sent: Sent, layout: Layout): string[] {
  const said = sent.applied.flatMap((a) => a.said).flatMap((s) => {
    const m = /^chart \{(\w+)\} /u.exec(s);
    return m?.[1] !== undefined && s.startsWith(crowdedChart(m[1])) ? [{ anchor: m[1], needs: s.slice(crowdedChart(m[1]).length) }] : [];
  });
  return said.flatMap(({ anchor, needs }) => {
    const now = lineOf(layout, anchor);
    if (now === null) return [];
    const [w = 0, h = 0] = [...needs.matchAll(/[\d.]+/gu)].map((m) => Number(m[0]));
    if (needs !== "none" && now.w >= w - 0.1 && now.h >= h - 0.1) return [];
    const put = needs === "none" ? "take `data labels` off its lines, or label one series" : `\`${needs}\` on its line gives them room, or fewer bars`;
    return [`- ${now.at} {${anchor}}: its value labels print over each other, at 8 points too: ${put}`];
  });
}
