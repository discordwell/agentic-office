// ao look --near on a deck: every piece whose ink lies within a given distance of a slide's edge, measured as the
// folder's near-edge facts are, from the engine's own fit of each slide. It draws nothing, so a margin is checked
// without measuring a drawing.
import { existsSync, readFileSync } from "node:fs";
import type { DeckProjection } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { slidePath } from "@agentic-office/service/ao/deck";
import { limitOf, type Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, readHost, type Paths } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { pagesOf } from "../xlsx/look.ts";
import { viewsOf } from "@agentic-office/deck/departs";
import { nearEdges } from "@agentic-office/deck/drawn";
import { openDeckTurn } from "./engine.ts";
import { wholeProjection } from "@agentic-office/deck/turn";
import { inksOf } from "@agentic-office/deck/image-parts";
import { leavingNoFolder } from "./look-at.ts";

const said = (text: string): Said => ({ exit: 2, text: `ao look: ${text}` });

/** The deck as the folder lays it out, in a turn of its own that writes nothing: each piece by its anchor. */
async function projected(p: Paths, env: NodeJS.ProcessEnv, limit: Limit): Promise<DeckProjection> {
  const ports = aoPorts(env, null, limit);
  return leavingNoFolder(p, null, async () => {
    try {
      const t = openDeckTurn(p, readHost(p) ?? newHost(), ports);
      const x = await wholeProjection(t);
      await t.close();
      return x;
    } finally {
      await ports.close();
    }
  });
}

/** `near`: inches, as the command wrote them; `pages`: the slides to list, all when absent. */
export async function deckNear(
  file: string,
  env: NodeJS.ProcessEnv,
  ask: { readonly near: string; readonly pages?: string | undefined },
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  const inches = Number(ask.near);
  if (!Number.isFinite(inches) || inches <= 0 || inches > 20)
    return said(`--near ${ask.near} is no distance: write it in inches, such as 0.5`);
  const opened = openPackage(new Uint8Array(readFileSync(p.file)), DEFAULT_LIMITS, [
    "presentation",
  ]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck === null || !deck.ok)
    return said(
      `${p.name} cannot be opened: ${opened.ok ? "its slides do not read" : opened.refusal.reason}`,
    );
  const count = deck.model.slides.length;
  const pages = pagesOf(ask.pages ?? `1-${count}`)?.filter((n) => n <= count);
  if (pages === undefined || pages.length === 0)
    return said(
      `--pages ${ask.pages ?? ""}: write slides as 3, 3-5 or 1,4, of the deck's ${count}`,
    );
  const x = await projected(p, env, limit);
  const views = viewsOf(x, deck.model);
  const ink = inksOf(opened.doc);
  const lines = pages.flatMap((n) => {
    const s = x.slides[n - 1];
    if (s === undefined) return [];
    return [...nearEdges(deck.model, n - 1, ink, Math.round(inches * 914_400))].map(
      ([m, where]) => {
        const v = views.get(m);
        const who = v === undefined ? "a piece" : `{${v.anchor}} ${v.placeholder ?? v.label}`;
        return `- ${slidePath(s, count)} ${who}: ${where}`;
      },
    );
  });
  const of = pages.length === count ? `${count} slides` : `slides ${pages.join(", ")}`;
  return {
    exit: 0,
    text:
      lines.length === 0
        ? `No piece's ink on ${of} of ${p.name} lies within ${inches} in of an edge.`
        : [
            `The pieces on ${of} of ${p.name} whose ink lies within ${inches} in of an edge, or past it:`,
            ...lines,
          ].join("\n"),
  };
}
