// doc.outline's END line when the renderer, not the core, cuts the headings to fit: the next call it names lists the
// rest at the depth the outline was read at.
import type { AnchorId, DraftRev } from "@agentic-office/types";
import { callRenderer } from "@agentic-office/tools";
import { expect, test } from "vitest";
import { GOLDEN_PROJECTION } from "../../fixtures/golden-projection.ts";
import { DOC_TOOLS, type DocOutline } from "../tools/index.ts";
import { renderOutline } from "./index.ts";

const MCP = callRenderer("mcp", DOC_TOOLS);

function outlineOf(footer: DocOutline["footer"]): DocOutline {
  return {
    header: GOLDEN_PROJECTION.header,
    blocks: 400,
    headings: Array.from({ length: 60 }, (_, k) => ({
      anchor: `h${String(k).padStart(5, "0")}` as AnchorId,
      level: 1 + (k % 3),
      label: null,
      text: `Heading number ${k} of the long report`,
      blocks: 6,
      pendingByOthers: 0,
    })),
    counts: {},
    replies: 0,
    stories: [{ scope: "body", blocks: 400, editable: { edit: true } }],
    pendingRevisions: { yours: 0, others: 0 },
    slots: [],
    protectedParts: [],
    turn: {
      draft: 0 as DraftRev,
      landed: 0,
      reverted: 0,
      displaced: [],
      openRefusals: [],
      unknownCalls: [],
    },
    notListed: 0,
    footer,
    sources: [],
  };
}

function nextCall(text: string): unknown {
  const end = text.split("\n").at(-1) ?? "";
  const call = /next: doc_outline (\{.*\}) · draft/.exec(end)?.[1];
  return call === undefined ? end : JSON.parse(call);
}

test("an outline the renderer cuts names the next call at the depth it was read at", () => {
  const more = renderOutline(
    outlineOf({ complete: false, next: { from: "h00060", depth: 3 } }),
    1_500,
    MCP,
  );
  const all = renderOutline(outlineOf({ complete: true }), 1_500, MCP);
  // The first heading not listed: headings are h00000, h00001,... in order.
  const cutAt = (text: string): string =>
    `h${String(text.match(/\{h\d{5}\}/g)?.length ?? 0).padStart(5, "0")}`;
  expect(cutAt(all)).not.toBe("h00000");
  expect(nextCall(more)).toEqual({ from: cutAt(more), depth: 3 });
  expect(nextCall(all)).toEqual({ from: cutAt(all), depth: 3 });
});
