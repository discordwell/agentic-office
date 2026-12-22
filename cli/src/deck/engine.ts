// A deck's turn for its folder: the deck session on typed.ts's turn. One command is one turn: the folder reads the
// projection whole, and a save sends the typed tools' own calls, then closes the turn, which writes.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import type { DeckApplied, DeckProjection, Refused } from "@agentic-office/contracts";
import type { Ports } from "../ports.ts";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { openTypedTurn, type typedTools, type TypedTurn } from "../typed.ts";

export type DeckSession = ReturnType<ReturnType<typeof typedTools>["deckSession"]>;
export type DeckTool = Parameters<DeckSession["write"]>[0];

export interface DeckTurn extends TypedTurn<DeckSession> {
  /** One typed write in this turn. */
  write(tool: DeckTool, input: object): Promise<DeckApplied | Refused>;
}

/** Reads past this many windows mean the projection does not end. */
const WINDOWS = 400;

/** Where a deck made in another's look keeps what of that one no layout holds (ao new --like). */
export const likePath = (p: Paths): string => join(p.state, "like.pptx");

export function openDeckTurn(p: Paths, host: HostRecord, ports: Ports): DeckTurn {
  const deckLike = (): Uint8Array | null => (existsSync(likePath(p)) ? new Uint8Array(readFileSync(likePath(p))) : null);
  const t = openTypedTurn(p, host, ports, "pptx", (tools, ...at) => tools.deckSession(...at), { everyLook: true, deckLike });
  return { ...t, write: (tool, input) => t.s.write(tool, input, t.call()) };
}

/** A file the deck session refuses to read, with the refusal's reason. */
export class DeckUnreadable extends Error {}

async function window(t: DeckTurn, input: object): Promise<DeckProjection> {
  const out = await t.s.read(input, t.call(), t.render);
  if ("outcome" in out) throw new DeckUnreadable(JSON.stringify(out.reason));
  if (!("projection" in out)) throw new DeckUnreadable("the read gave no projection");
  return out.projection;
}

/**
 * The projection whole: every slide, window by window, under the header of a read with every layout of the masters
 * (a read that asks for the layouts prints no slide).
 */
export async function wholeProjection(t: DeckTurn): Promise<DeckProjection> {
  const { header } = await window(t, { layouts: true });
  const first = await window(t, {});
  const slides = [...first.slides];
  let next = first.footer.next;
  let n = 0;
  while (next !== null && n++ < WINDOWS) {
    const w = await window(t, { slides: next.slides });
    slides.push(...w.slides.filter((s) => !slides.some((x) => x.anchor === s.anchor)));
    next = w.footer.next;
  }
  if (next !== null) throw new Error(`the read of ${first.header.doc} does not end`);
  return {
    ...first,
    header,
    slides,
    footer: { complete: true, shown: slides.length, of: slides.length, next: null },
  };
}
