// One call's PDF session, on a door in memory, with PDFium in this thread and no second reader: what it wrote is read
// back by PDFium and by the core's own reader.
import { randomBytes } from "node:crypto";
import {
  NO_ATTACHMENTS,
  NO_CALCULATOR,
  NO_FONTS,
  NO_RENDERER,
  type PdfApplied,
  type Refused,
  type SessionAttachments,
} from "@agentic-office/contracts";
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash } from "@agentic-office/files";
import { policyOf } from "@agentic-office/host/session";
import { newId, type Entropy, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { packageFaces } from "@agentic-office/runtime/faces";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { openPdfSession } from "@agentic-office/service/engine";
import type { PdfHeld } from "@agentic-office/service/session/pdf";
import { regexRunner } from "@agentic-office/tools/regex";
import type { CallId, DraftRev, PdfOp, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "../door.ts";
import { readOf, type Read } from "./open.ts";

export const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

export interface PdfTurn {
  /** Edits in the core's own terms, all of them or none. */
  apply(ops: readonly PdfOp[]): Promise<PdfApplied | Refused>;
  /** Closes the turn, which writes the file, and gives it with what the session read of it. */
  close(): Promise<{ readonly file: Uint8Array; readonly read: Read }>;
}

export interface By {
  readonly author: string;
  readonly now: Date;
}

/** A turn on a file that the call has read. */
export function openTurn(read: Read, by: By, beside: PdfHeld["beside"] = {}, attachments: SessionAttachments = NO_ATTACHMENTS): PdfTurn {
  const clock = { now: () => by.now };
  const file = newId<"file">(clock, ENTROPY);
  const { bytes } = read.doc;
  const door = new MemoryDoor({ id: file, open: { bytes, hash: digest("sha256", bytes).slice("sha256:".length) as ContentHash } }, "file.pdf");
  const actor: ToolActor = { principal: "local", kind: "person", author: by.author };
  const s = openPdfSession(
    {
      door,
      sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, by.now),
      entropy: ENTROPY,
      clock,
      policy: policyOf("direct", [], null, false, by.author),
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: NO_CALCULATOR,
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments,
      pdfium: read.engine,
      pdfjs: null,
    },
    newId<"session">(clock, ENTROPY),
    "turn-1" as TurnId,
    actor,
    { faces: packageFaces(), held: read.draft, beside },
  );
  let draft = 0;
  return {
    async apply(ops) {
      const { result } = await s.apply(file, { base: draft as DraftRev, ops }, `change-${draft}` as CallId);
      if (result.outcome === "applied") draft = result.draft.after;
      return result;
    },
    async close() {
      const last = s.now();
      await s.closeTurn("end_of_turn");
      return { file: door.now().bytes, read: last === null ? read : readOf(last, read.engine) };
    },
  };
}
