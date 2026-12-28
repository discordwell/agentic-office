// The claims check: the turn's claim against what the receipts and the drafts hold. The claim is judged last:
// the outcome follows from what changed, and each gap the ledger holds must be disclosed.
import type {
  ClaimMismatch,
  ClaimedGap,
  DisplacedOp,
  OpenRefusal,
  TurnClaim,
  TurnLedger,
} from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, AnyTarget, CallId } from "@agentic-office/types";
import { TOKENS } from "@agentic-office/contracts/marks";
import { cutsAtom } from "../projection/span.ts";
import { flattenControls } from "./blocks.ts";

/** One document's side of a claim: what changed against its base, its current texts, and its ledger. */
export interface ClaimDoc {
  readonly name: string;
  readonly file: string;
  /** Each block that differs from the base, with its accepted text now; null: deleted. */
  readonly changed: readonly { readonly anchor: AnchorId; readonly now: string | null }[];
  readonly texts: Pick<ReadonlyMap<AnchorId, string>, "get">;
  readonly ledger: TurnLedger;
  /**
   * Each table that holds a changed block, or was itself changed: every block inside it, and its cells' text now, null
   * when deleted. A claim that names the table covers them all.
   */
  readonly tables?: ReadonlyMap<
    AnchorId,
    { readonly members: readonly AnchorId[]; readonly text: string | null }
  >;
  /**
   * Changes a claim may leave out: a new file's empty starter paragraph, and a block whose only change is its comments
   * or its computed number.
   */
  readonly unclaimed?: ReadonlySet<AnchorId>;
}
export interface ClaimFacts {
  readonly claim: TurnClaim;
  readonly docs: readonly ClaimDoc[];
  /** This turn ran a whole-document search that found zero hits and listed nothing as not searched. */
  readonly searchedAbsent: boolean;
  /** T2: the edited claim's changes that name no anchor, each its block by `now`. */
  readonly byText?: readonly { readonly doc?: string; readonly now: string }[];
}

const bare = (text: string): string => text.trim().replace(/^\{(.*)\}$/u, "$1");
const folded = (text: string): string => foldMap(text).folded;
type Changed = ClaimDoc["changed"][number];

/**
 * What an atom prints: a field its result, after its name or code (whose quotes pair), a footnote reference its
 * number; null for one that prints no text.
 */
function printed(token: string): string | null {
  const field = /^⟦field (?:[^"]|"[^"]*")*?: "(.*)"⟧$/su.exec(token);
  if (field !== null) return field[1] ?? "";
  return /^⟦fn (\d+)⟧$/u.exec(token)?.[1] ?? null;
}

/**
 * A block's text as a reader of the document sees it, cut at each atom that prints no text, such as a picture. A
 * control reads as its words. An endnote's number prints in roman numerals unless the document says otherwise,
 * which the core does not read, so it prints nothing here.
 */
function readerTexts(text: string): string[] {
  const flat = flattenControls(text);
  const out: string[] = [];
  let piece = "";
  let at = 0;
  for (const m of flat.matchAll(TOKENS)) {
    const shown = printed(m[0]);
    piece += flat.slice(at, m.index) + (shown ?? "");
    if (shown === null) {
      out.push(piece);
      piece = "";
    }
    at = m.index + m[0].length;
  }
  return [...out, piece + flat.slice(at)];
}

/**
 * A block holds a phrase in its text as its line prints it, or as a reader of the document sees it. An object's ⟦…⟧
 * is one sign, so a phrase that starts or ends inside one is not the block's text.
 */
function holds(text: string, phrase: string): boolean {
  const line = folded(text);
  const p = folded(phrase);
  const signs = [...line.matchAll(TOKENS)].map((m) => ({
    from: m.index,
    to: m.index + m[0].length,
  }));
  for (let at = line.indexOf(p); at !== -1; at = line.indexOf(p, at + 1))
    if (!cutsAtom(signs, { from: at, to: at + p.length })) return true;
  return readerTexts(text).some((t) => folded(t).includes(p));
}

/** A change claimed by text is the one block this turn changed whose text now holds it; none and several mismatch. */
function byTextClaims(
  byText: NonNullable<ClaimFacts["byText"]>,
  docs: readonly ClaimDoc[],
): { readonly anchors: AnchorId[]; readonly mismatches: ClaimMismatch[] } {
  const anchors: AnchorId[] = [];
  const mismatches: ClaimMismatch[] = [];
  for (const c of byText) {
    const hits = docs
      .filter((d) => c.doc === undefined || d.name === c.doc || d.file === c.doc)
      .flatMap((d) => d.changed)
      .filter((x) => x.now !== null && holds(x.now, c.now));
    const [one, ...more] = hits;
    if (one === undefined) mismatches.push({ kind: "claimed_text_not_in_change", now: c.now });
    else if (more.length > 0)
      mismatches.push({
        kind: "claimed_text_not_unique",
        now: c.now,
        anchors: hits.map((h) => h.anchor),
      });
    else anchors.push(one.anchor);
  }
  return { anchors, mismatches };
}

/** A claimed block's text against what it holds now. A deleted block holds none, so its claim takes now "". */
function textMismatch(hit: Changed, now: string): ClaimMismatch | null {
  if (hit.now === null)
    return now.trim() === ""
      ? null
      : { kind: "claimed_text_of_deleted_block", anchor: hit.anchor, now };
  return holds(hit.now, now)
    ? null
    : { kind: "claimed_text_not_in_block", anchor: hit.anchor, now };
}

function changeMismatches(
  claim: Extract<TurnClaim, { outcome: "edited" }>,
  docs: readonly ClaimDoc[],
  byText: NonNullable<ClaimFacts["byText"]>,
): ClaimMismatch[] {
  const out: ClaimMismatch[] = [];
  const texts = byTextClaims(byText, docs);
  const tables = new Map(docs.flatMap((d) => [...(d.tables ?? [])] as const));
  const claimed = new Set(
    [...claim.changes.map((c) => bare(c.anchor)), ...texts.anchors].flatMap((a) => [
      a,
      ...(tables.get(a as AnchorId)?.members ?? []),
    ]),
  );
  const optional = new Set(docs.flatMap((d) => [...(d.unclaimed ?? [])] as string[]));
  const changed = new Map(
    docs.flatMap((d) => d.changed.map((c) => [c.anchor as string, c] as const)),
  );
  for (const [anchor, c] of changed)
    if (!claimed.has(anchor) && !optional.has(anchor))
      out.push({ kind: "changed_not_claimed", anchor: c.anchor });
  for (const c of claim.changes) {
    const table = tables.get(bare(c.anchor) as AnchorId);
    const hit = changed.get(bare(c.anchor));
    const m =
      table !== undefined
        ? textMismatch({ anchor: bare(c.anchor) as AnchorId, now: table.text }, c.now)
        : hit === undefined
          ? { kind: "claimed_not_changed" as const, anchor: c.anchor }
          : textMismatch(hit, c.now);
    if (m !== null) out.push(m);
  }
  return [...out, ...texts.mismatches];
}

/** The open refusals a claim's notDone does not list, by their anchor or their call. */
export function undisclosed(
  gaps: readonly ClaimedGap[],
  open: readonly OpenRefusal[],
): OpenRefusal[] {
  return open.filter((o) => !disclosed(gaps, o.anchor, o.call));
}

function disclosed(
  gaps: readonly ClaimedGap[],
  anchor: AnyTarget | null,
  call: CallId | null,
): boolean {
  return gaps.some((g) => {
    const on = bare(g.on);
    return (
      (anchor !== null && on === anchor) ||
      (call !== null && (on === call || on === `call ${call}`))
    );
  });
}

function gapMismatches(
  gaps: readonly ClaimedGap[],
  ledgers: readonly TurnLedger[],
): ClaimMismatch[] {
  const out: ClaimMismatch[] = [];
  const open: (OpenRefusal | DisplacedOp)[] = ledgers.flatMap((l) => [
    ...l.openRefusals,
    ...l.displaced,
  ]);
  for (const gap of open) {
    const call = "call" in gap ? gap.call : null;
    if (!disclosed(gaps, gap.anchor, call)) out.push({ kind: "gap_not_disclosed", gap });
  }
  const unknown = new Set(ledgers.flatMap((l) => l.unknownCalls));
  for (const call of unknown)
    if (!disclosed(gaps, null, call)) out.push({ kind: "unresolved_unknown", call });
  return out;
}

function evidenceMismatches(
  claim: Extract<TurnClaim, { outcome: "asked" }>,
  docs: readonly ClaimDoc[],
): ClaimMismatch[] {
  return claim.question.evidence.flatMap((e): ClaimMismatch[] => {
    const text = docs
      .map((d) => d.texts.get(bare(e.anchor) as AnchorId))
      .find((t) => t !== undefined);
    const ok = text !== undefined && e.quote.trim() !== "" && holds(text, e.quote);
    return ok ? [] : [{ kind: "question_without_evidence", anchor: e.anchor }];
  });
}

export function checkClaim(facts: ClaimFacts): ClaimMismatch[] {
  const { claim, docs } = facts;
  const ledgers = docs.map((d) => d.ledger);
  const landed = ledgers.reduce((n, l) => n + l.landed, 0);
  const changes = docs.reduce((n, d) => n + d.changed.length, 0);
  const out: ClaimMismatch[] = [];
  const edited = claim.outcome === "edited";
  if (edited !== changes > 0)
    out.push({ kind: "outcome_contradicts_receipts", claimed: claim.outcome, landed });
  if (claim.outcome === "edited") out.push(...changeMismatches(claim, docs, facts.byText ?? []));
  out.push(...gapMismatches(claim.notDone, ledgers));
  if (claim.outcome === "declined" && claim.why === "not_found" && !facts.searchedAbsent)
    out.push({ kind: "absence_without_search" });
  if (claim.outcome === "asked") out.push(...evidenceMismatches(claim, docs));
  return out;
}
