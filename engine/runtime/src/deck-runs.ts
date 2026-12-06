// The deck tools' handlers and doc.create's for a deck: each binds a manifest to the deck session of its call's turn
// and renders the session's output with the one renderer for it. In a session of several formats, mixed-runs.ts sends
// each call to the doors of the file it names. Exit 0 for applied or a read, 3 for refused.
import { renderedResult } from "./render-runs.ts";
import type {
  DeckApplied,
  DeckArmSwitches,
  DeckFormatSet,
  DeckViewSwitches,
  Refused,
} from "@agentic-office/contracts";
import {
  renderDeckCheckReport,
  renderDeckWriteResult,
  renderFinishResult,
  renderRefusal,
} from "@agentic-office/contracts/results";
import type { DeckSession, DeckTool } from "@agentic-office/service";
import type { ToolCallContext, ToolResult } from "@agentic-office/tools";

/** About the most one result holds. */
const BUDGET = 16_000;

export type DeckRun = (
  s: DeckSession,
  input: unknown,
  ctx: ToolCallContext,
) => Promise<ToolResult<unknown>>;

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";
const result = (output: unknown, text: string, exit: 0 | 3): ToolResult<unknown> => ({
  output,
  text,
  exit,
});

const writer =
  (tool: DeckTool): DeckRun =>
  async (s, input, ctx) => {
    const out: DeckApplied | Refused = await s.write(tool, input, ctx.call);
    return result(
      out,
      renderDeckWriteResult(out, tool, BUDGET, ctx.render),
      isRefused(out) ? 3 : 0,
    );
  };

type Rendered = Exclude<Awaited<ReturnType<DeckSession["render"]>>, Refused>;

/** "Georgia drawn as DejaVu Serif, whose widths differ, so line breaks may differ". */
const substitutedText = (s: Rendered["substituted"][number]): string =>
  `${s.font} drawn as ${s.drawnWith}${s.widthsEqual ? ", with the same widths" : ", whose widths differ, so line breaks may differ"}`;

/**
 * A render as the model reads it. A tool result carries text only on every surface (kernel/tools McpAnswer and the
 * CLI print text), so a drawn slide cannot reach the model: the result names the slides drawn and each font drawn
 * with a substitute, and never claims an image.
 */
function renderedText(out: Rendered): { readonly text: string; readonly exit: 0 | 3 } {
  if (out.failed !== null)
    return {
      text: [
        `NOT RENDERED "${out.doc}" · draft ${out.draft} · ${out.failed.why.replaceAll("_", " ")}: ${out.failed.detail}`,
        "positions and fit are as the last result printed them",
        `END render · failed · draft ${out.draft}`,
      ].join("\n"),
      exit: 3,
    };
  const slides = out.images.map((i) => i.slide);
  return {
    text: [
      `RENDERED "${out.doc}" · draft ${out.draft} · ${slides.length === 1 ? "slide" : "slides"} ${slides.join(", ")} drawn · no image reaches you in this version`,
      out.substituted.length === 0
        ? "no font was drawn with a substitute"
        : `drawn with a substitute: ${out.substituted.map(substitutedText).join("; ")}`,
      `END render · drawn · draft ${out.draft}`,
    ].join("\n"),
    exit: 0,
  };
}

export const DECK_RUNS: Readonly<Record<string, DeckRun>> = {
  "deck.read": async (s, input, ctx) => {
    const out = await s.read(input, ctx.call, ctx.render);
    return isRefused(out)
      ? result(out, renderRefusal(out, "deck.read", BUDGET, ctx.render), 3)
      : result("icons" in out ? out.icons : out.projection, out.text, 0);
  },
  "doc.search": async (s, input, ctx) => {
    const out = await s.search(input, ctx.call, ctx.render);
    return isRefused(out)
      ? result(out, renderRefusal(out, "doc.search", BUDGET, ctx.render), 3)
      : result(out.output, out.text, 0);
  },
  "deck.render": async (s, input, ctx) => {
    const out = await s.render(input, ctx.call);
    if (isRefused(out))
      return result(out, renderRefusal(out, "deck.render", BUDGET, ctx.render), 3);
    const r = renderedText(out);
    return result(out, r.text, r.exit);
  },
  "doc.render": async (s, input, ctx) => {
    const out = await s.docRender(input, ctx.call, { images: ctx.images === true });
    return isRefused(out)
      ? result(out, renderRefusal(out, "doc.render", BUDGET, ctx.render), 3)
      : renderedResult(out, ctx.render);
  },
  "doc.edit": writer("doc.edit"),
  "doc.insert": writer("doc.insert"),
  "doc.delete": writer("doc.delete"),
  "doc.format": writer("doc.format"),
  "doc.revert": writer("doc.revert"),
  "deck.bullets": writer("deck.bullets"),
  "deck.place": writer("deck.place"),
  "deck.slides": writer("deck.slides"),
  "deck.table": writer("deck.table"),
  "deck.shapes": writer("deck.shapes"),
  "deck.picture": writer("deck.picture"),
  "deck.style": writer("deck.style"),
  "deck.chart": writer("deck.chart"),
  "doc.check": async (s, input, ctx) => {
    const out = await s.check(input, ctx.call);
    return isRefused(out)
      ? result(out, renderRefusal(out, "doc.check", BUDGET, ctx.render), 3)
      : result(out, renderDeckCheckReport(out, BUDGET, ctx.render), 0);
  },
  "doc.create": async (s, input, ctx) => {
    const out = await s.create(input, ctx.call, ctx.render);
    return isRefused(out)
      ? result(out, renderRefusal(out, "doc.create", BUDGET, ctx.render), 3)
      : result(out.output, out.text, 0);
  },
  "doc.finish": async (s, input, ctx) => {
    const { result: out, fix } = await s.finish(input, ctx.call);
    const text = renderFinishResult(out, BUDGET, ctx.render, { deck: true, fix });
    return result(out, text, out.accepted ? 0 : 3);
  },
};

/** doc.outline of a deck: its header and slide lines, as deck.read prints them. */
export const outlineAsRead = (input: unknown): Readonly<Record<string, unknown>> => {
  const doc =
    typeof input === "object" && input !== null && "doc" in input ? { doc: input.doc } : {};
  return { ...doc, layouts: true };
};

/** The deck switches a host serves, and the formats its sessions hold beside the deck. */
export interface DeckHost {
  readonly view: DeckViewSwitches;
  readonly arm: DeckArmSwitches;
  readonly set: DeckFormatSet;
}
