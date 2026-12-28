// A deck's turn on its file on disk: the deck session on typed.ts's turn.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { openDeckSession, type DeckSession } from "@agentic-office/service/engine";
import type { Ports } from "../ports.ts";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { openTypedTurn, type TypedTurn } from "../typed.ts";
import type { DeckTurn } from "@agentic-office/deck/turn";

/** Where a deck made in another's look keeps what of that one no layout holds (ao new --like). */
export const likePath = (p: Paths): string => join(p.state, "like.pptx");

export function openDeckTurn(p: Paths, host: HostRecord, ports: Ports): DeckTurn & TypedTurn<DeckSession> {
  const deckLike = (): Uint8Array | null => (existsSync(likePath(p)) ? new Uint8Array(readFileSync(likePath(p))) : null);
  const t = openTypedTurn(p, host, ports, "pptx", openDeckSession, { wholeRead: true, everyLook: true, deckLike });
  return {
    ...t,
    version: () => t.door.onDisk().version,
    bytes: () => new Uint8Array(readFileSync(p.file)),
    write: (tool, input) => t.s.write(tool, input, t.call()),
  };
}
