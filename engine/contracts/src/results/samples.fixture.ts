// Seeded results for the renderers' properties: every refusal code, applied results with long texts, ledgers with
// displaced operations and open refusals, and people's changes since the base.
import type {
  AnchorId,
  CallId,
  CommentKey,
  DraftRev,
  IdempotencyKey,
  OpId,
  PartName,
  RevisionKey,
  ToolActor,
  VersionId,
} from "@agentic-office/types";
import type { DisplacedOp, TurnLedger } from "../ledger.ts";
import type { Place } from "../projection.ts";
import type { Applied, ChangedUnit, Refused, WriteResult } from "../receipt.ts";
import type { RefusalReason } from "../refusal.ts";
import { REFUSAL_CODES, type RefusalCode } from "../codes.ts";
import { deckReasons } from "../deck/samples.fixture.ts";
import { pdfReasons } from "../pdf/samples.fixture.ts";
import { sheetReasons } from "../sheet/samples.fixture.ts";
import { NEXT_STEP } from "../codes.ts";

export type Rnd = () => number;

export function random(seed: number): Rnd {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = Math.imul(a ^ (a >>> 15), a | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export const pick = <T>(rnd: Rnd, xs: readonly T[]): T => xs[Math.floor(rnd() * xs.length)] as T;
export const int = (rnd: Rnd, n: number): number => Math.floor(rnd() * n);
const ALPHABET = "0123456789abcdefghjkmnpqrstvwxyz";
export const anchor = (rnd: Rnd): AnchorId =>
  Array.from({ length: 6 }, () => pick(rnd, ALPHABET.split(""))).join("") as AnchorId;
const WORDS = [
  "fee",
  "the",
  "monthly",
  "$7.25",
  "appeal",
  "30 days",
  "clerk",
  "⟦fn 1⟧",
  "county",
  "notice",
  "rises",
];
export const text = (rnd: Rnd, max = 60): string =>
  Array.from({ length: 1 + int(rnd, max) }, () => pick(rnd, WORDS)).join(" ");
const AGENT: ToolActor = { principal: "u", kind: "agent", author: "ao agent (Mara Holtby)" };
const PEOPLE: readonly ToolActor[] = [
  { principal: "u", kind: "person", author: "Mara Holtby" },
  { principal: "v", kind: "person", author: "Talia Ferro" },
];
const place = (rnd: Rnd): Place => ({
  under: rnd() < 0.3 ? null : `${1 + int(rnd, 9)}. ${text(rnd, 4)}`,
  nth: 1 + int(rnd, 40),
});

function displaced(rnd: Rnd): DisplacedOp {
  return {
    op: (1 + int(rnd, 20)) as OpId,
    anchor: anchor(rnd),
    yours: text(rnd),
    theirs: text(rnd),
    actor: pick(rnd, PEOPLE),
  };
}

export function ledger(rnd: Rnd): TurnLedger {
  return {
    draft: int(rnd, 9) as DraftRev,
    landed: int(rnd, 30),
    reverted: int(rnd, 3),
    displaced: Array.from({ length: int(rnd, 3) }, () => displaced(rnd)),
    openRefusals: Array.from({ length: int(rnd, 4) }, () => ({
      call: `call-${int(rnd, 99)}` as CallId,
      tool: pick(rnd, ["doc.edit", "doc.delete", "doc.insert"] as const),
      code: pick(rnd, REFUSAL_CODES),
      anchor: rnd() < 0.2 ? null : anchor(rnd),
      asked: text(rnd, 6),
    })),
    unknownCalls: rnd() < 0.3 ? [`call-${int(rnd, 99)}` as CallId] : [],
  };
}

const candidates = (rnd: Rnd, n = int(rnd, 3)) =>
  Array.from({ length: n }, () => ({
    anchor: anchor(rnd),
    text: text(rnd, 20),
    why: pick(rnd, ["typo", "contains", "nearby"] as const),
  }));

/** One reason of each code, with its data drawn. */
export function reasonOf(code: RefusalCode, rnd: Rnd): RefusalReason {
  const a = anchor(rnd);
  const table: { readonly [K in RefusalCode]: () => Extract<RefusalReason, { code: K }> } = {
    ...sheetReasons(rnd),
    ...deckReasons(rnd),
    ...pdfReasons(rnd),
    document_not_found: () => ({
      code: "document_not_found",
      doc: "x.docx",
      candidates: ["notice.docx"],
    }),
    anchor_malformed: () => ({
      code: "anchor_malformed",
      given: "q8c2hw",
      why: "bad_check_char",
      didYouMean: candidates(rnd),
    }),
    anchor_not_found: () => ({
      code: "anchor_not_found",
      anchor: a,
      fate: { fate: "deleted", byOp: 2 as OpId, inDraft: 3 as DraftRev },
      candidates: candidates(rnd),
    }),
    expected_text_mismatch: () => ({
      code: "expected_text_mismatch",
      anchor: a,
      expect: text(rnd, 5),
      blockText: text(rnd, 200),
      closest: { text: "$6.50", differs: "at character 4" },
      elsewhere: candidates(rnd),
    }),
    text_not_found: () => ({
      code: "text_not_found",
      index: 0,
      expect: "$7.52",
      closest: { anchor: a, text: "$7.25", differs: "at character 3" },
      notSearched: int(rnd, 3),
    }),
    text_matches_several: () => ({
      code: "text_matches_several",
      index: 0,
      expect: "$7.25",
      candidates: [1, 2].map((occurrence) => ({
        anchor: anchor(rnd),
        occurrence,
        place: place(rnd),
        text: text(rnd, 8),
      })),
    }),
    ambiguous_occurrence: () => ({
      code: "ambiguous_occurrence",
      anchor: a,
      expect: "fee",
      matches: [1, 2].map((occurrence) => ({
        occurrence,
        before: text(rnd, 4),
        match: "fee",
        after: text(rnd, 4),
      })),
    }),
    stale_target: () => ({
      code: "stale_target",
      anchor: a,
      base: 1 as DraftRev,
      current: 3 as DraftRev,
      textNow: text(rnd, 100),
      by:
        rnd() < 0.5
          ? { kind: "your_op", op: 2 as OpId }
          : { kind: "person", actor: pick(rnd, PEOPLE) },
    }),
    no_change: () => ({
      code: "no_change",
      index: 0,
      why: pick(rnd, ["same_text", "already_deleted", "empty_batch", "nothing_to_revert"] as const),
    }),
    protected_part: () => ({ code: "protected_part", anchor: a, part: "section_properties" }),
    read_only_scope: () => ({ code: "read_only_scope", anchor: a, scope: "fn" }),
    opaque_target: () => ({ code: "opaque_target", anchor: a, construct: "textbox" }),
    would_drop_atom: () => ({
      code: "would_drop_atom",
      anchor: a,
      atoms: ["⟦fn 1⟧"],
      how: "missing",
    }),
    overlaps_foreign_revision: () => ({
      code: "overlaps_foreign_revision",
      anchor: a,
      revision: {
        key: "rev:7" as RevisionKey,
        kind: "insertion",
        author: "Talia Ferro",
        date: "2026-11-02T10:31:00Z",
        yours: false,
        text: text(rnd, 30),
      },
    }),
    unsafe_revision_shape: () => ({
      code: "unsafe_revision_shape",
      anchor: a,
      shape: "revision_without_author",
    }),
    markup_in_text: () => ({ code: "markup_in_text", index: 0, found: "anchor", at: 4 }),
    batch_overlap: () => ({ code: "batch_overlap", first: 0, second: 1, anchor: a }),
    revert_blocked: () => ({ code: "revert_blocked", op: 1 as OpId, dependents: [2 as OpId] }),
    own_revision: () => ({
      code: "own_revision",
      revisions: ["rev:41" as RevisionKey],
      ops: [2 as OpId],
    }),
    revision_not_found: () => ({
      code: "revision_not_found",
      key: "rev:99",
      candidates: [
        {
          key: "rev:7" as RevisionKey,
          kind: "insertion",
          author: "Talia Ferro",
          text: text(rnd, 30),
        },
      ],
    }),
    reapply_displaced: () => ({ code: "reapply_displaced", anchor: a, displaced: displaced(rnd) }),
    unsupported_in_v1: () => ({
      code: "unsupported_in_v1",
      capability: "table_structure",
      anchor: a,
    }),
    invalid_input: () => ({
      code: "invalid_input",
      issues: [
        { path: "edits[0].expect", problem: "missing", expected: "a string", didYouMean: null },
      ],
    }),
    limit_exceeded: () => ({ code: "limit_exceeded", limit: "ops_per_call", max: 100, got: 101 }),
    turn_closed: () => ({ code: "turn_closed", closedBy: "end_of_turn" }),
    core_fault: () => ({
      code: "core_fault",
      guard: "effect_mismatch",
      id: "changed_text_differs",
    }),
    comment_not_found: () => ({
      code: "comment_not_found",
      anchor: a,
      comment: text(rnd, 12),
      listed: Array.from({ length: int(rnd, 3) }, (_, k) => ({
        key: `cmt:${k + 1}` as CommentKey,
        author: pick(rnd, ["Jane Doe", "Legal"] as const),
        text: text(rnd, 40),
      })),
    }),
    style_not_found: () => ({
      code: "style_not_found",
      style: text(rnd, 12),
      type: pick(rnd, ["paragraph", "character"] as const),
      latent: pick(rnd, [true, false] as const),
      candidates: Array.from({ length: int(rnd, 3) }, (_, k) => ({
        id: `Style${k}`,
        name: text(rnd, 12),
      })),
    }),
    slot_not_found: () => ({
      code: "slot_not_found",
      name: text(rnd, 10),
      candidates: Array.from({ length: int(rnd, 3) }, (_, k) => ({
        name: `name${k + 1}`,
        kind: pick(rnd, ["rich_text", "merge_field", "tag"] as const),
        title: k === 0 ? null : text(rnd, 12),
        anchor: a,
      })),
    }),
    contents_refused: () => ({
      code: "contents_refused",
      anchor: a,
      why: pick(rnd, ["place", "no_heading", "no_caption", "listed"] as const),
      list: pick(rnd, [null, a]),
      left: pick(rnd, [null, "a section break stands in it"]),
      lines: pick(rnd, [[], [a]]),
      labels: Array.from({ length: int(rnd, 3) }, () => text(rnd, 8)),
    }),
    name_taken: () => ({ code: "name_taken", name: `${text(rnd, 12)}.docx`, made: rnd() < 0.5 }),
    format_not_served: () => ({
      code: "format_not_served",
      format: pick(rnd, ["xlsx", "pptx"] as const),
      served: rnd() < 0.5 ? ["docx"] : [],
    }),
  };
  return table[code]();
}

export function refusedOf(reason: RefusalReason, rnd: Rnd): Refused {
  return {
    outcome: "refused",
    written: false,
    call: `call-${int(rnd, 99)}` as CallId,
    draft: int(rnd, 9) as DraftRev,
    reason,
    changedSinceBase:
      rnd() < 0.4
        ? [
            {
              actor: pick(rnd, PEOPLE),
              version: "ver-2" as VersionId,
              blocks: [{ anchor: anchor(rnd), change: "text", now: text(rnd, 20) }],
            },
          ]
        : [],
    turn: ledger(rnd),
    next: NEXT_STEP[reason.code],
    sendInstead: null,
  };
}

function unit(rnd: Rnd, a: AnchorId): ChangedUnit {
  const actor = rnd() < 0.9 ? AGENT : pick(rnd, PEOPLE);
  const p = place(rnd);
  const kind = int(rnd, 4);
  if (kind === 3)
    return {
      change: "comment",
      action: pick(rnd, ["add", "reply", "resolve"] as const),
      anchor: a,
      place: p,
      comment: `cmt:${int(rnd, 9) + 1}` as CommentKey,
      quote: text(rnd, 30),
      text: text(rnd, 60),
      actor,
    };
  if (kind === 0) return { change: "inserted", anchor: a, place: p, after: text(rnd), actor };
  if (kind === 1) return { change: "deleted", anchor: a, place: p, before: text(rnd), actor };
  return {
    change: "text",
    anchor: a,
    place: p,
    before: text(rnd, 120),
    after: text(rnd, 120),
    actor,
  };
}

export function appliedOf(rnd: Rnd): Applied {
  const n = 1 + int(rnd, 6);
  const anchors = Array.from({ length: n + int(rnd, 3) }, () => anchor(rnd));
  return {
    outcome: "applied",
    call: `call-${int(rnd, 99)}` as CallId,
    key: "k" as IdempotencyKey,
    replayed: rnd() < 0.2,
    actor: AGENT,
    mode: rnd() < 0.8 ? "tracked" : "direct",
    via: "core",
    draft: { before: 1 as DraftRev, after: 2 as DraftRev },
    asked: Array.from({ length: n }, (_, k) => ({
      op: (k + 1) as OpId,
      kind: pick(rnd, ["replace_text", "insert_blocks", "delete_blocks"] as const),
      anchors: [anchors[k] as AnchorId],
      evidence: {
        before: text(rnd, 150),
        after: text(rnd, 150),
        matched: { occurrence: 1, of: 1 },
        landedAs: { insertedWords: 1, deletedWords: 1 },
        kept: ["⟦fn 1⟧ in place"],
      },
    })),
    changed: anchors.map((a) => unit(rnd, a)),
    revisions: [],
    decisions: [],
    surfaces: [
      { surface: { story: "body" }, state: "proven_changed", proof: "block_diff" },
      { surface: { story: "fn" }, state: "proven_unchanged", proof: "bytes_equal" },
      {
        surface: { part: "/word/styles.xml" as PartName },
        state: "proven_unchanged",
        proof: "bytes_equal",
      },
    ],
    notes: [
      { note: "folded", count: 2, kinds: ["quote"] },
      { note: "older_base_accepted", given: 0 as DraftRev, current: 1 as DraftRev },
    ],
    changedSinceBase:
      rnd() < 0.5
        ? [
            {
              actor: pick(rnd, PEOPLE),
              version: "ver-2" as VersionId,
              blocks: [{ anchor: anchor(rnd), change: "deleted", now: null }],
            },
          ]
        : [],
    turn: ledger(rnd),
  };
}

export function resultOf(rnd: Rnd): WriteResult {
  const k = rnd();
  if (k < 0.45) return appliedOf(rnd);
  if (k < 0.9) return refusedOf(reasonOf(pick(rnd, REFUSAL_CODES), rnd), rnd);
  return {
    outcome: "unknown",
    call: "call-1" as CallId,
    cause: pick(rnd, ["response_lost", "timeout", "host_unreachable"] as const),
    resolve: { how: "repeat_same_call" },
  };
}
