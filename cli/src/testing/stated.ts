// A turn that asks the agent for its claim, as a host of the library runs the folder session (closing "stated"), on a
// Word file on disk: ao's door, sidecar and folder store, Word's session, and the folder session over it. ao's own
// commands close with the built claim (host/session.ts), which no claim of the agent's can miss.
import { randomBytes } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  NO_ATTACHMENTS,
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  surfaceFor,
  type DocPolicy,
  type DocSession,
  type DocSessionDeps,
  type FinishInput,
} from "@agentic-office/contracts";
import { expressibleOver, type SaveResult } from "@agentic-office/contracts/folder";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { openFolderSession, type OpenedFolderSession } from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import type { CallId, TurnId } from "@agentic-office/types";
import { regexRunner } from "@agentic-office/tools/regex";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, writeHost } from "@agentic-office/host/state";
import { DiskFolderStore } from "@agentic-office/host/store";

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
  maxOpsPerTurn: 1000,
  closing: "stated",
  literalText: true,
  dropBlocks: true,
};

export interface Stated {
  readonly folder: OpenedFolderSession;
  /** body.md as the agent's file tools read it. */
  body(): string;
  /** body.md's lines through `edit`, as an agent's editor leaves them. */
  edit(edit: (lines: string[]) => string[]): void;
  /** doc_save with this claim; `changes` name lines by their anchors. */
  save(claim: FinishInput): Promise<SaveResult>;
  /** The last save's text, as the agent reads it. */
  text(r: SaveResult): string;
}

let calls = 0;
const call = (): CallId => `stated-${++calls}` as CallId;

/**
 * One turn on `file`, its folder laid out beside it, in `mode`. `more`: deps a test adds, as a converter, with which
 * the folder draws pages.md. `over`: the session the folder writes through, as a test puts it round the file's own.
 */
export async function statedTurn(
  file: string,
  mode: "direct" | "tracked" = "direct",
  more: Partial<DocSessionDeps> = {},
  over: (doc: DocSession) => DocSession = (doc) => doc,
): Promise<Stated> {
  const p = pathsOf(file);
  const host = newHost();
  writeHost(p, host);
  const doc = openDocSession(
    {
      door: new DiskVersionDoor(p, host.file, null),
      sidecar: aoHost().sidecar(p.file),
      entropy: { bytes: (n) => new Uint8Array(randomBytes(n)) },
      clock: { now: () => new Date() },
      policy: { ...POLICY, modeOf: () => mode },
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: NO_CALCULATOR,
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments: NO_ATTACHMENTS,
      pdfium: NO_PDFIUM,
      pdfjs: NO_PDFJS,
      ...more,
    },
    host.session,
    "turn-1" as TurnId,
    aoHost().actor("Agent"),
  );
  const switches = {
    shape: "person" as const,
    fileChars: 12_000,
    expressible: expressibleOver(surfaceFor(CONTROL_SWITCHES).manifests.map((m) => m.name)),
    closing: "stated" as const,
    ...(mode === "tracked" ? { trackedBy: "asked" as const } : {}),
  };
  const folder = await openFolderSession(over(doc), new DiskFolderStore(host.file, p.folder), switches);
  const path = join(p.folder, "body.md");
  return {
    folder,
    body: () => readFileSync(path, "utf8"),
    edit: (edit) => writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n")),
    save: (claim) => folder.save(claim, call()),
    text: (r) => folder.text(r, 20_000),
  };
}
