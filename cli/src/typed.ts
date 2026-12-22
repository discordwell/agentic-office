// The session a workbook's, a deck's or a PDF's folder reaches: the door over the file and the side store
// in `<file>.ao/.state/`, as Word's are, and the format's session of the engine's tools (createDocTools) in this
// process, reached by its doors and not by any tool's text. One command is one turn.
import { randomBytes } from "node:crypto";
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  type DocPolicy,
} from "@agentic-office/contracts";
import { createDocTools, type DocTools } from "@agentic-office/runtime";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import type { VersionId } from "@agentic-office/files";
import type { CallId, Clock, Entropy, ToolActor, TurnId } from "@agentic-office/ids";
import { callRenderer, type CallRenderer } from "@agentic-office/tools";
import { regexRunner } from "@agentic-office/tools/regex";
import type { AoSideStore } from "@agentic-office/runtime/ao";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { signerOf } from "@agentic-office/service/core/comments";
import { AO_AUTHOR, aoHost } from "@agentic-office/host/host";
import type { Ports, TypedFormat } from "./ports.ts";
import { readUndos, writeHost, type HostRecord, type Paths } from "@agentic-office/host/state";

const CLOCK: Clock = { now: () => new Date() };
const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

/**
 * The control switches and the built closing. A workbook, a deck and a PDF are written directly, and a save takes any
 * number of operations: every cell of a long deck's tables may change in one.
 */
const POLICY: DocPolicy = {
  modeOf: () => "direct",
  protectedParts: () => [],
  docArm: () => CONTROL_SWITCHES,
  sheetView: () => CONTROL_SHEET_VIEW,
  sheetArm: () => CONTROL_SHEET_ARM,
  deckView: () => CONTROL_DECK_VIEW,
  deckArm: () => CONTROL_DECK_ARM,
  pdfView: () => CONTROL_PDF_VIEW,
  pdfArm: () => CONTROL_PDF_ARM,
  maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
  closing: "built",
};

/** The format's host for createDocTools, for one file of the format. */
function toolsOf(format: TypedFormat, deps: Parameters<typeof createDocTools>[0]): DocTools {
  if (format === "xlsx")
    return createDocTools(deps, CONTROL_SWITCHES, {
      view: CONTROL_SHEET_VIEW,
      arm: CONTROL_SHEET_ARM,
      set: "xlsx",
    });
  if (format === "pptx")
    return createDocTools(deps, CONTROL_SWITCHES, null, {
      view: CONTROL_DECK_VIEW,
      arm: CONTROL_DECK_ARM,
      set: "pptx",
    });
  return createDocTools(deps, CONTROL_SWITCHES, null, null, {
    view: CONTROL_PDF_VIEW,
    arm: CONTROL_PDF_ARM,
    set: "pdf",
  });
}

/** The format's engine tools over the file's door and side store. */
export const typedTools = (
  format: TypedFormat,
  door: DiskVersionDoor,
  sidecar: AoSideStore,
  ports: Ports,
  policy: DocPolicy = POLICY,
): DocTools =>
  toolsOf(format, {
    door,
    sidecar,
    entropy: ENTROPY,
    clock: CLOCK,
    policy,
    limits: DEFAULT_LIMITS,
    regex: regexRunner,
    ...ports.of(format),
  });

/**
 * The name a workbook's or a PDF's new notes carry: the one `--author` named as it was typed, or the person an agent's
 * host names; "" where nobody is named, as a note needs no name and a file goes out under its sender's own.
 */
export function noteAuthor(host: HostRecord): string {
  const actor = aoHost().actor(host.author);
  return actor.author === AO_AUTHOR ? "" : signerOf(actor).trim();
}

/** One command's turn on a format's session of the engine's tools, reached by its doors and not by any tool's text. */
export interface TypedTurn<S> {
  readonly s: S;
  readonly door: DiskVersionDoor;
  readonly render: CallRenderer;
  /** A new call's id in this turn. */
  call(): CallId;
  /** Ends the turn, which writes what its writes left, and keeps only the versions a later command needs and `also`. */
  close(also?: readonly VersionId[]): Promise<void>;
}

/**
 * A folder's turn: the format's session over the file's door and side store. Its close keeps the file's version, the
 * one the next turn goes on from, the seed (ao look counts its pages beside the file's), and each version ao undo can
 * go back to. `folder`: a workbook folder's own policy, the command's time for each evaluation, no widening of text
 * columns, and a save as one batch; a deck folder's, every slide and look flag in one read, and a PDF folder's, every page.
 */
export function openTypedTurn<S extends { closeTurn(why: "end_of_turn"): Promise<unknown> }>(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  format: TypedFormat,
  sessionOf: (tools: DocTools, session: HostRecord["session"], turn: TurnId, actor: ToolActor) => S,
  folder: Pick<DocPolicy, "calcDeadlineMs" | "widenCutText" | "wholeSave" | "wholeRead" | "everyLook" | "deckLike"> = {},
): TypedTurn<S> {
  const turns = host.turns + 1;
  writeHost(p, { ...host, turns });
  const door = new DiskVersionDoor(p, host.file, null);
  const sidecar = aoHost().sidecar(p.file);
  const policy = { ...POLICY, ...folder };
  const tools = typedTools(format, door, sidecar, ports, policy);
  const actor: ToolActor = { ...aoHost().actor(host.author), author: noteAuthor(host) };
  const s = sessionOf(tools, host.session, `turn-${turns}` as TurnId, actor);
  let calls = 0;
  return {
    s,
    door,
    render: callRenderer(
      "mcp",
      tools.tools.map((x) => x.manifest),
    ),
    call: () => `ao-${turns}-${++calls}` as CallId,
    async close(also = []) {
      await s.closeTurn("end_of_turn");
      const carried = (await sidecar.carried(host.session, host.file))?.version;
      const seed = door.seed()?.version;
      const keep = new Set<VersionId>([
        door.onDisk().version,
        ...[carried, seed].filter((v) => v !== undefined),
        ...readUndos(p).flatMap((u) => [u.before, u.after]),
        ...also,
      ]);
      door.keepOnly(keep);
      await sidecar.keepOnly(keep);
    },
  };
}
