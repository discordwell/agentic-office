// A session that holds files of several formats: one kernel over one core per format, so the turn, its ledger, its
// claim and its close are one, with each format's doors on it. A write goes to the core of the file it names; a tool
// several formats serve asks formatOf which door to use. Each door reads only drafts of its own format, which the
// runtime's route guarantees, so the kernel's state is the union of the parts.
import type {
  DocFormat,
  DocSession,
  DocSessionDeps,
  FinishResult,
  RefusalFacts,
  Refused,
} from "@agentic-office/contracts";
import type { CallId, SessionId, ToolActor, TurnId } from "@agentic-office/types";
import { deckCore } from "./deck/core.ts";
import { deckClaimFix } from "./deck/fix.ts";
import { deckDoors, type DeckSession } from "./deck/session.ts";
import { pdfCore } from "./pdf/core.ts";
import { pdfClaimFix } from "./pdf/fix.ts";
import { pdfDoors, type PdfSession } from "./pdf/session.ts";
import type { PdfParts } from "./pdf/types.ts";
import type { DeckParts } from "./deck/types.ts";
import { wordCore } from "./docx/core.ts";
import type { WordParts } from "./docx/types.ts";
import { coreForName, formatOfName } from "./kernel/cores.ts";
import { resolveDoc } from "./kernel/docs.ts";
import { openKernel, type Kernel } from "./kernel/kernel.ts";
import { refuse } from "./kernel/refuse.ts";
import type { CoreOf, KernelState } from "./kernel/state.ts";
import { wordDoors } from "./session.ts";
import { sheetCore } from "./sheet/core.ts";
import { claimFix } from "./sheet/fix.ts";
import { sheetDoors, type SheetSession } from "./sheet/session.ts";
import type { SheetParts } from "./sheet/types.ts";

type Any = WordParts | SheetParts | DeckParts | PdfParts;
type RefusedTool = Refused["turn"]["openRefusals"][number]["tool"];
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;
type Input = Readonly<Record<string, unknown>>;
/** The formats a session of several holds, in the order its doors and texts list them. */
export type HeldFormat = "docx" | "xlsx" | "pptx" | "pdf";

export interface MixedSession {
  readonly formats: readonly HeldFormat[];
  /** Each held format's doors on the one kernel; null for a format the session does not hold. */
  readonly doc: DocSession | null;
  readonly sheet: SheetSession | null;
  readonly deck: DeckSession | null;
  readonly pdf: PdfSession | null;
  /** The turn's own calls, which every door answers alike. */
  readonly turn: Pick<DocSession, "turnCheck" | "closeTurn" | "clientUnknown" | "drafts">;
  /** The format of the file a call names by its `doc`; null when it names none the session can tell. */
  formatOf(input: unknown): Promise<DocFormat | null>;
  /** A tool sent with a file of a format it does not take: invalid_input naming what it takes and what reads this one. */
  wrongFormat(
    tool: RefusedTool,
    input: unknown,
    call: CallId,
    takes: readonly HeldFormat[],
    file: DocFormat,
  ): Promise<Refused>;
  /** The kernel's finish, and for a claim not accepted, the claim every format's drafts support, as one call. */
  finish(
    input: unknown,
    call: CallId,
  ): Promise<{ readonly result: FinishResult; readonly fix: CorrectedCall | null }>;
}

const KIND: Readonly<Record<DocFormat, string>> = {
  docx: "a Word file",
  xlsx: "a workbook",
  pptx: "a deck",
  pdf: "a PDF",
};
const READ: Readonly<Record<HeldFormat, string>> = {
  docx: "doc.read for the Word file",
  xlsx: "sheet.read for the workbook",
  pptx: "deck.read for the deck",
  pdf: "pdf.read for the PDF",
};
const isHeld = (f: DocFormat, held: readonly HeldFormat[]): f is HeldFormat =>
  held.some((h) => h === f);

const docOf = (input: unknown): string | undefined =>
  typeof input === "object" && input !== null && "doc" in input && typeof input.doc === "string"
    ? input.doc
    : undefined;

/** The kernel with only the drafts of some formats, for a format's own claim fix. */
const only = (s: KernelState<Any>, keep: (f: DocFormat) => boolean): KernelState<Any> => ({
  ...s,
  docs: new Map([...s.docs].filter(([, d]) => keep(d.core.format))),
});

/** The workbook's fix over its drafts, the PDF's over its, and the deck's over the rest (Word's among them), joined. */
function joinedFix(s: KernelState<Any>, sent: unknown): CorrectedCall {
  const parts = [
    deckClaimFix(
      only(s, (f) => f !== "xlsx" && f !== "pdf"),
      sent,
    ),
    claimFix(only(s, (f) => f === "xlsx") as unknown as KernelState<SheetParts>, sent),
    pdfClaimFix(
      only(s, (f) => f === "pdf"),
      sent,
    ),
  ].map((c) => c.input);
  const list = (key: string): unknown[] =>
    parts.flatMap((p) => (Array.isArray(p[key]) ? (p[key] as unknown[]) : []));
  const changes = list("changes");
  const unverified = list("unverified");
  const notDone = [...new Map(list("notDone").map((n) => [JSON.stringify(n), n])).values()];
  const input: Record<string, unknown> =
    changes.length > 0
      ? { outcome: "edited", changes }
      : { outcome: "no_change", why: "already_satisfied" };
  if (unverified.length > 0) input["unverified"] = unverified;
  if (notDone.length > 0) input["notDone"] = notDone;
  return { tool: "doc.finish", input };
}

function coresOf(deps: DocSessionDeps, formats: readonly HeldFormat[]): CoreOf<Any>[] {
  const made: Readonly<Record<HeldFormat, () => CoreOf<Any>>> = {
    docx: () => wordCore(deps),
    xlsx: () => sheetCore(deps),
    pptx: () => deckCore(deps),
    pdf: () => pdfCore(deps),
  };
  return formats.map((f) => made[f]());
}

export function openMixedSession(
  deps: DocSessionDeps,
  formats: readonly HeldFormat[],
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): MixedSession {
  const k = openKernel<Any>(deps, coresOf(deps, formats), session, turn, actor);
  const held = (f: HeldFormat): boolean => formats.includes(f);
  return {
    formats,
    // Each door is handed the one kernel; it reaches only the drafts of its own format.
    doc: held("docx") ? wordDoors(k as unknown as Kernel<WordParts>, session, turn, actor) : null,
    sheet: held("xlsx")
      ? sheetDoors(k as unknown as Kernel<SheetParts>, session, turn, actor)
      : null,
    deck: held("pptx") ? deckDoors(k as unknown as Kernel<DeckParts>, session, turn, actor) : null,
    pdf: held("pdf")
      ? pdfDoors(k as unknown as Kernel<PdfParts>, deps, { session, turn, actor })
      : null,
    turn: {
      turnCheck: () => k.turnCheck(),
      closeTurn: (why) => k.closeTurn(why),
      clientUnknown: (call, cause) => k.clientUnknown(call, cause),
      drafts: () => k.drafts(),
    },
    formatOf: (input) =>
      k.serial(async (s) => {
        const named = await resolveDoc(s, docOf(input));
        return named.ok ? (formatOfName(named.name) ?? coreForName(s, named.name).format) : null;
      }),
    wrongFormat: (tool, input, call, takes, file) => {
      const kinds = takes.map((f) => KIND[f]).join(" or ");
      const read = isHeld(file, formats) ? `, or ${READ[file]}` : "";
      const original: Input = typeof input === "object" && input !== null ? (input as Input) : {};
      return k.serial((s) =>
        refuse(
          s,
          null,
          call,
          tool,
          {
            code: "invalid_input",
            issues: [
              {
                path: "doc",
                problem: `${tool} takes ${kinds}, and this file is ${KIND[file]}`,
                expected: `${kinds} of the session${read}`,
                didYouMean: null,
              },
            ],
          },
          original,
        ),
      );
    },
    async finish(input, call) {
      const result = await k.finish(input, call);
      const judged = !result.accepted && !("notJudged" in result) && !("invalid" in result);
      return { result, fix: judged ? await k.serial(async (s) => joinedFix(s, input)) : null };
    },
  };
}
