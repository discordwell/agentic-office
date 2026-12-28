// A deck's bytes as the place a save works on (@agentic-office/deck/pass): the deck session opened over a door and a
// side store that live in memory and end with the call. Calls share nothing, so any number run at once in one process.
import { randomBytes } from "node:crypto";
import {
  CONTROL_DECK_ARM,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  DECK_TABLE,
  docRender,
  NO_CALCULATOR,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  withClosing,
  type DocPolicy,
  type DocSessionDeps,
  type SessionAttachments,
} from "@agentic-office/contracts";
import { laidAsFiled } from "@agentic-office/deck/laid-out";
import type { DeckPlace } from "@agentic-office/deck/pass";
import type { DeckTurn } from "@agentic-office/deck/turn";
import type { FileId, VersionId } from "@agentic-office/files";
import { newId, type Clock, type Entropy, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { packMetrics } from "@agentic-office/service/core/fit";
import { openDeckSession } from "@agentic-office/service/engine";
import { callRenderer } from "@agentic-office/tools";
import { regexRunner } from "@agentic-office/tools/regex";
import type { CallId, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "../door.ts";
import { openFile } from "../open.ts";

/** What the session calls the file: a name of its format. */
const NAME = "file.pptx";
const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };
/** Every operation a line can say, written directly, in as many as the edits ask. */
const POLICY: DocPolicy = {
  modeOf: () => "direct",
  protectedParts: () => [],
  docArm: () => CONTROL_SWITCHES,
  sheetView: () => CONTROL_SHEET_VIEW,
  sheetArm: () => CONTROL_SHEET_ARM,
  // Nothing of a line is held to the deck's ways or measured (as-filed.ts).
  deckView: () => ({ view: "p_a", classes: false, geometry: "boxes" }),
  deckArm: () => CONTROL_DECK_ARM,
  pdfView: () => CONTROL_PDF_VIEW,
  pdfArm: () => CONTROL_PDF_ARM,
  maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
  closing: "built",
  wholeRead: true,
  everyLook: true,
};
const RENDER = callRenderer("mcp", withClosing([...DECK_TABLE, docRender], "built"));

/** The pictures the edits bring, by the names their lines give them. */
function brought(pictures: ReadonlyMap<string, Uint8Array>): SessionAttachments {
  const all = [...pictures.keys()].map((name) => ({ name, file: `image:${name}` as FileId }));
  return {
    list: () => all,
    find: (name) => all.find((a) => a.name === name) ?? { nearest: [] },
    read(file) {
      const name = file.slice("image:".length);
      return Promise.resolve({ name, bytes: pictures.get(name) ?? new Uint8Array() });
    },
  };
}

export interface MemoryPlace extends DeckPlace {
  /** The file as it stands, null while it is as it was given. */
  written(): Uint8Array | null;
}

export interface PlaceOptions {
  /** Whose name what it writes carries where a deck names anybody, as on a comment. */
  readonly author?: string;
  readonly now?: Date;
  /** Nothing is done beside the edits but what they make untrue. */
  readonly onlyAsked?: boolean;
  /** The pictures the edits bring, by the names their lines give them. */
  readonly pictures?: ReadonlyMap<string, Uint8Array>;
}

/** `given`: held as a copy, as a caller may write into its bytes while a call runs. */
export function placeOf(
  given: Uint8Array,
  { author = "", now = new Date(0), onlyAsked = true, pictures = new Map() }: PlaceOptions = {},
): MemoryPlace {
  const held = openFile(given);
  const { bytes } = held;
  const only = onlyAsked ? ({ onlyAsked: true } as const) : {};
  const clock: Clock = { now: () => now };
  const file = newId<"file">(clock, ENTROPY);
  const session = newId<"session">(clock, ENTROPY);
  const actor: ToolActor = { principal: "local", kind: "person", author };
  const door = new MemoryDoor({ id: file, open: held }, NAME);
  const deps: DocSessionDeps = {
    door,
    sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, now),
    entropy: ENTROPY,
    clock,
    policy: { ...POLICY, ...only },
    limits: DEFAULT_LIMITS,
    regex: regexRunner,
    calculator: NO_CALCULATOR,
    fonts: packMetrics(),
    renderer: NO_RENDERER,
    attachments: brought(pictures),
    pdfium: NO_PDFIUM,
    pdfjs: NO_PDFJS,
  };
  let turns = 0;
  const open = (): DeckTurn => {
    const turn = ++turns;
    const s = openDeckSession(deps, session, `turn-${turn}` as TurnId, actor);
    let calls = 0;
    const call = (): CallId => `call-${turn}-${++calls}` as CallId;
    return {
      s,
      render: RENDER,
      ...only,
      call,
      version: () => door.now().version,
      bytes: () => door.now().bytes,
      write: (tool, input) => s.write(tool, input, call()),
      async close() {
        await s.closeTurn("end_of_turn");
      },
    };
  };
  return {
    ...only,
    own: null,
    layOut: (t, on) => laidAsFiled(t, on.keep),
    overs: new Map(),
    open,
    there: (name) => pictures.has(name),
    wrote: () => undefined,
    putBack: (version: VersionId) => Promise.resolve(door.putBack(version)),
    written: () => (door.now().bytes === bytes ? null : door.now().bytes),
  };
}
