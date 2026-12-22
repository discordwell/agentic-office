// A PDF's turn for its folder: the PDF session of the typed tools (typed.ts) over the file's door and side store,
// reached by its doors and not by the tools' texts. One command is one turn: the folder reads the projection whole,
// and a save sends the fills and notes the typed tools take, then closes the turn, which writes.
import type { PdfProjection, RefusalReason } from "@agentic-office/contracts";
import type { Ports } from "../ports.ts";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { openTypedTurn, typedTools, type TypedTurn } from "../typed.ts";

export type PdfSession = ReturnType<ReturnType<typeof typedTools>["pdfSession"]>;
export type PdfTurn = TypedTurn<PdfSession>;

export const openPdfTurn = (p: Paths, host: HostRecord, ports: Ports): PdfTurn =>
  openTypedTurn(p, host, ports, "pdf", (tools, ...at) => tools.pdfSession(...at), { wholeRead: true });

/** A file the PDF session refuses to read, with why in a reader's words. */
export class PdfUnreadable extends Error {}

/** Why the PDF session refuses to read a file, in a reader's words. */
export function unreadWhy(r: RefusalReason): string {
  if (r.code === "invalid_input" && r.issues[0] !== undefined) return r.issues[0].problem;
  if (r.code === "unsupported_in_v1" && r.capability === "encrypted_pdf")
    return "it is encrypted, with a password or in a way ao does not read: give a copy of it saved without its password";
  return JSON.stringify(r);
}

/** The projection whole: the form, every page and the notes, in one read. */
export async function wholeProjection(t: PdfTurn): Promise<PdfProjection> {
  const out = await t.s.read({}, t.call(), t.render);
  if ("outcome" in out) throw new PdfUnreadable(unreadWhy(out.reason));
  return out.projection;
}
