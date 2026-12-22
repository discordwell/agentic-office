// A command is one turn, so a load drops the proposals of earlier turns: only their record and the draft they carried
// go on.
import {
  AnchorMapSchema,
  DraftRevSchema,
  VersionIdSchema,
  type Applied,
  type CarriedDraft,
  type JournalEntry,
  type TurnStatement,
  type TurnTerminal,
} from "@agentic-office/contracts";
import type {
  AnchorMap,
  AnyAnchorEntry,
  FileId,
  IdempotencyKey,
  ProposalId,
  SessionId,
  TurnId,
  TurnStamp,
  VersionId,
} from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { z } from "zod";

import type { AoSideStore } from "./ports.ts";

export interface SideProposal {
  readonly proposal: ProposalId;
  readonly turn: TurnId;
  readonly journal: JournalEntry[];
}

export interface SideClosed {
  readonly turn: TurnId;
  readonly terminal: TurnTerminal;
  readonly statement: TurnStatement;
}

/** What a side store keeps from one command to the next: ids, anchors and dates, never a document's text. */
export interface SideKept {
  readonly carried: Record<string, CarriedDraft>;
  readonly anchors: Record<string, AnchorMap<AnyAnchorEntry>>;
  readonly stamps: Record<string, string[]>;
  next: number;
}

/** The whole state: what is kept, and the open turn's proposals and the last closed turn, which hold its text. */
export interface SideHeld extends SideKept {
  readonly proposals: SideProposal[];
  closed: SideClosed | null;
}

export const SideKeptSchema: Schema<SideKept> = z.strictObject({
  carried: z.record(
    z.string(),
    z.strictObject({ draft: DraftRevSchema, version: VersionIdSchema }),
  ),
  anchors: z.record(z.string(), AnchorMapSchema),
  stamps: z.record(z.string(), z.array(z.string())),
  next: z.number().int().min(1),
});

/** Where a side store's state lives between commands. */
export interface SideRows {
  /** The state a command before left; null before the first. */
  load(): Promise<SideHeld | null>;
  save(held: SideHeld): Promise<void>;
  /** A version's anchors kept outside the state, across a close (ao kept-anchors.ts). */
  keptAnchors?(version: VersionId): AnchorMap<AnyAnchorEntry> | undefined;
  keepAnchors?(version: VersionId, map: AnchorMap<AnyAnchorEntry>): void;
  /** The anchors of the file's last version kept so. */
  lastKept?(): AnchorMap<AnyAnchorEntry> | undefined;
}

/** The part of the state a store that keeps no text writes. */
export const keptOf = (h: SideHeld): SideKept => ({
  carried: h.carried,
  anchors: h.anchors,
  stamps: h.stamps,
  next: h.next,
});

/**
 * ao's own name for a version, from the SHA-256 of its bytes in hex. A side store keys each kept version's anchors by
 * it, so a reader of the store's version finds them by its bytes.
 */
export const aoVersionOf = (sha256: string): VersionId => `ver-${sha256.slice(0, 16)}` as VersionId;

/** w:date to the second, as Word writes it. */
const wDate = (ms: number): string => `${new Date(ms).toISOString().slice(0, 19)}Z`;

const empty = (): SideHeld => ({
  carried: {},
  anchors: {},
  stamps: {},
  proposals: [],
  closed: null,
  next: 1,
});

export class SideStore implements AoSideStore {
  readonly #rows: SideRows;
  readonly #held: Promise<SideHeld>;
  readonly #dated: Date | null;

  /** `dated`: the date every turn's stamp takes in place of the turn's start, as the host's SOURCE_DATE_EPOCH sets it. */
  constructor(rows: SideRows, dated: Date | null = null) {
    this.#rows = rows;
    this.#dated = dated;
    this.#held = rows.load().then((h) => h ?? empty());
    // A load that fails throws at the first call; until then nothing waits on it.
    this.#held.catch(() => undefined);
  }

  /** Drops the anchors of every version but these, as the door drops their bytes. */
  async keepOnly(versions: ReadonlySet<VersionId>): Promise<void> {
    const h = await this.#held;
    for (const v of Object.keys(h.anchors)) if (!versions.has(v as VersionId)) delete h.anchors[v];
    await this.#rows.save(h);
  }

  async carried(session: SessionId, file: FileId): Promise<CarriedDraft | undefined> {
    return (await this.#held).carried[`${session}|${file}`];
  }

  async carry(session: SessionId, file: FileId, at: CarriedDraft): Promise<void> {
    const h = await this.#held;
    h.carried[`${session}|${file}`] = at;
    await this.#rows.save(h);
  }

  /**
   * A kept map is held from its first read: the folder's next command must find the anchors its files name, and the
   * kept maps outside the state can be pruned or cleaned away in between.
   */
  async anchorMap(version: VersionId): Promise<AnchorMap<AnyAnchorEntry> | undefined> {
    const h = await this.#held;
    const held = h.anchors[version];
    if (held !== undefined) return held;
    const kept = this.#rows.keptAnchors?.(version);
    if (kept === undefined) return undefined;
    h.anchors[version] = kept;
    await this.#rows.save(h);
    return kept;
  }

  async putAnchorMap(version: VersionId, map: AnchorMap<AnyAnchorEntry>): Promise<void> {
    const h = await this.#held;
    h.anchors[version] = map;
    this.#rows.keepAnchors?.(version, map);
    await this.#rows.save(h);
  }

  /** Those of the version the folder was laid out from; with no folder, the last ones kept of the file. */
  async lastAnchors(): Promise<AnchorMap<AnyAnchorEntry> | undefined> {
    const h = await this.#held;
    const laidOut = Object.values(h.carried).at(-1);
    return laidOut === undefined ? this.#rows.lastKept?.() : h.anchors[laidOut.version];
  }

  /**
   * Each command is a turn: a change the author made in an earlier one is the agent's own in this one, and so is any
   * other change under the author's name, which a folder closed and opened again has no date of (byAuthor). That
   * folder's store starts empty, so the file's own dates (`held`) keep a SOURCE_DATE_EPOCH turn off an earlier one's.
   */
  async allocateStamp(
    file: FileId,
    author: string,
    startedAt: Date,
    held: readonly string[] = [],
  ): Promise<TurnStamp> {
    const h = await this.#held;
    const used = (h.stamps[file] ??= []);
    const earlier = [...used];
    const taken = new Set([...used, ...held]);
    let ms = Math.floor((this.#dated ?? startedAt).getTime() / 1000) * 1000;
    while (taken.has(wDate(ms))) ms += 1000;
    const date = wDate(ms);
    used.push(date);
    await this.#rows.save(h);
    return { author, date, earlier, byAuthor: true };
  }

  async openProposal(
    _session: SessionId,
    turn: TurnId,
    _file: FileId,
    _base: VersionId,
    _stamp: TurnStamp,
  ): Promise<ProposalId> {
    const h = await this.#held;
    const proposal = `proposal-${h.next++}` as ProposalId;
    h.proposals.push({ proposal, turn, journal: [] });
    await this.#rows.save(h);
    return proposal;
  }

  async appendJournal(proposal: ProposalId, entry: JournalEntry): Promise<void> {
    const h = await this.#held;
    proposalIn(h, proposal).journal.push(entry);
    await this.#rows.save(h);
  }

  async journal(proposal: ProposalId): Promise<readonly JournalEntry[]> {
    return [...proposalIn(await this.#held, proposal).journal];
  }

  async receiptByKey(key: IdempotencyKey): Promise<Applied | undefined> {
    for (const p of (await this.#held).proposals)
      for (const e of p.journal)
        if (e.kind === "applied" && e.receipt.key === key) return e.receipt;
    return undefined;
  }

  async closeTurn(
    turn: TurnId,
    terminal: TurnTerminal,
    statement: TurnStatement,
  ): Promise<"closed" | "already_closed"> {
    const h = await this.#held;
    const had = h.closed?.turn === turn;
    h.closed = { turn, terminal, statement };
    await this.#rows.save(h);
    return had ? "already_closed" : "closed";
  }
}

function proposalIn(h: SideHeld, proposal: ProposalId): SideProposal {
  const p = h.proposals.find((x) => x.proposal === proposal);
  if (p === undefined) throw new Error(`no proposal ${proposal}`);
  return p;
}
