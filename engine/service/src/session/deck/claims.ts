// The claims check for a deck: each claimed change names a slide, a piece or a bullet, which covers every change on or
// inside it in the base or the draft, so a box that lost or took bullets is changed; a class write is claimed once, by
// its class or one member. `now` is judged on what it means (claim-meaning.ts), against the text a read shows with its
// marks taken off; each change the turn made is claimed; each layout defect a write added is in `unverified` or
// `notDone` where the arm showed it; every gap is disclosed, as v1 rules.
import type {
  ClaimedChangeByText,
  ClaimJudging,
  ClaimMismatch,
  DeckChangedUnit,
  TurnClaim,
} from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors, type BoundDeck } from "../../core/anchors/deck-bind.ts";
import { deckChanges, type DeckTurn } from "../../core/card/deck-card.ts";
import { chartWordsNow } from "../../core/card/deck-chart.ts";
import { deckLayoutStatements } from "../../core/checks/deck-turn.ts";
import { geometryWord } from "../../core/pieces/labels.ts";
import { plainText } from "../../core/pieces/text.ts";
import { pieceAt, type PieceModel } from "../../core/pml/index.ts";
import type { FontMetricsSource } from "@agentic-office/contracts";
import { boxText } from "@agentic-office/contracts/deck-view";
import { gapMismatches } from "../sheet/claim-disclosed.ts";
import { gone, heldBy, meant, plain } from "./claim-meaning.ts";
import type { DeckDraft, DeckView } from "./types.ts";

type Judging = ClaimJudging<DeckDraft, string, "pptx">;
type Change = Extract<TurnClaim, { outcome: "edited" }>["changes"][number];
type Judged = { hit: DeckChangedUnit[]; mismatch: ClaimMismatch | null };

const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");
const nowOf = (c: DeckChangedUnit): string | null =>
  c.change === "text" || c.change === "inserted"
    ? c.after
    : c.change === "look" || c.change === "moved" || c.change === "chart"
      ? c.text
      : c.change === "slide"
        ? c.what
        : null;

interface Side {
  readonly view: DeckView;
  readonly changes: readonly DeckChangedUnit[];
}

/** Whether a change's unit is the claimed unit or sits on or inside it, in one draft's binding. */
function inside(b: BoundDeck, anchor: string, c: DeckChangedUnit): boolean {
  const n = b.nodeOf(anchor as AnchorId);
  const m = b.nodeOf(c.anchor);
  if (n === null || m === null || n.slide !== m.slide) return false;
  if (n.kind === "slide") return true;
  return n.path.length < m.path.length && n.path.every((x, i) => m.path[i] === x);
}

/**
 * The changes a claimed anchor covers: its own, every change inside its slide or piece in the base or the draft, and
 * the slide it sits on when the turn added that slide, whose pieces are no changes of their own.
 */
function covered(side: Side, anchor: string): DeckChangedUnit[] {
  const now = bindDeckAnchors(side.view.state.deck, side.view.state.anchors);
  const was = bindDeckAnchors(side.view.base.deck, side.view.base.anchors);
  const n = now.nodeOf(anchor as AnchorId);
  const own = n === null ? null : now.anchorOf(n.slide, "slide", []);
  return side.changes.filter(
    (c) =>
      c.anchor === anchor ||
      (c.change === "slide" && c.what === "added" && c.anchor === own) ||
      inside(now, anchor, c) ||
      inside(was, anchor, c),
  );
}

/** Each paragraph's words on the slide an anchor names in the draft: what an added or copied slide holds now. */
function slideWords(view: DeckView, anchor: string): string[] {
  const n = bindDeckAnchors(view.state.deck, view.state.anchors).nodeOf(anchor as AnchorId);
  const s = n === null ? undefined : view.state.deck.slides.find((x) => x.key === n.slide);
  const walk = (ps: readonly PieceModel[]): string[] =>
    ps
      .flatMap((p) => [
        ...(p.text?.paragraphs ?? []).map(plainText),
        ...(p.kind === "chart" ? chartWordsNow(view.state.doc, p).split("\n") : []),
        ...walk(p.children),
      ])
      .filter((t) => t !== "");
  return s === undefined ? [] : walk(s.pieces);
}

/** Words a claim may name a piece by: its kind, its shape, its name. */
const KIND_WORDS: Readonly<Partial<Record<PieceModel["kind"], readonly string[]>>> = {
  picture: ["picture", "image", "photo"],
  group: ["group", "card", "timeline", "step"],
  shape: ["shape", "card", "box"],
  table: ["table"],
};

/** Whether `want` names the piece the turn added at `anchor` by what it is: "table of 4 options". */
function namesMadePiece(side: Side, anchor: string, want: string): boolean {
  const added = side.changes.some(
    (c) => c.anchor === anchor && c.change === "piece" && c.before === null,
  );
  const n = bindDeckAnchors(side.view.state.deck, side.view.state.anchors).nodeOf(
    anchor as AnchorId,
  );
  const slide = n === null ? undefined : side.view.state.deck.slides.find((s) => s.key === n.slide);
  const p = slide === undefined || n === null ? null : pieceAt(slide.pieces, n.path);
  if (!added || p === null) return false;
  const words = [
    ...(KIND_WORDS[p.kind] ?? []),
    ...(p.geometry === null ? [] : [geometryWord(p.geometry), "shape"]),
    p.name,
  ].map((x) => plain(x));
  return words.some((x) => x !== "" && want.includes(x));
}

const sectionOf = (deck: DeckView["state"]["deck"], key: number): string | null =>
  deck.sections.find((x) => x.slides.some((k) => k === key))?.name ?? null;

/** A slide the turn put in another section, or whose section it renamed: a section edit has no unit of its own. */
function sectionMoved(sides: readonly Side[], anchor: string): boolean {
  return sides.some((s) => {
    const n = bindDeckAnchors(s.view.state.deck, s.view.state.anchors).nodeOf(anchor as AnchorId);
    return (
      n?.kind === "slide" &&
      sectionOf(s.view.base.deck, n.slide) !== sectionOf(s.view.state.deck, n.slide)
    );
  });
}

/** Whether the turn changed the deck's sections, which counts as an edit though no unit holds it. */
const sectionsChanged = (s: Side): boolean =>
  JSON.stringify(s.view.base.deck.sections.map((x) => [x.name, x.slides])) !==
  JSON.stringify(s.view.state.deck.sections.map((x) => [x.name, x.slides]));

/** The class writes of the turn a claimed anchor names: by the class's id, "class <id>", or one of its members. */
function classesOf(sides: readonly Side[], anchor: string): readonly DeckTurn["classes"][number][] {
  return sides
    .flatMap((s) => s.view.state.turn.classes)
    .filter(
      (k) =>
        k.id === anchor || `class ${k.id}` === anchor || k.members.includes(anchor as AnchorId),
    );
}

/** A claimed change, with the changes it covers: every member of a class write it names by its class or one member. */
function judgeOne(sides: readonly Side[], c: Change): Judged {
  const anchor = bare(c.anchor);
  const classes = classesOf(sides, anchor);
  const members = new Set(classes.flatMap((k) => k.members));
  const reach = sides.flatMap((s) => s.changes).filter((h) => members.has(h.anchor));
  if (classes.some((k) => k.id === anchor || `class ${k.id}` === anchor))
    return {
      hit: reach,
      mismatch: reach.length === 0 ? { kind: "claimed_not_changed", anchor } : null,
    };
  const r = judgeChange(sides, c);
  return { hit: [...r.hit, ...reach], mismatch: r.mismatch };
}

/** What a changed unit is, in a slide claim's words: "chart", "picture", "bullet", "title". */
function changeWords(s: Side, h: DeckChangedUnit): string[] {
  if (h.change === "slide") return [];
  if (h.change === "chart") return ["chart"];
  const pick = (b: BoundDeck, deck: DeckView["state"]["deck"]): PieceModel | null => {
    const n = b.nodeOf(h.anchor);
    const slide = n === null ? undefined : deck.slides.find((x) => x.key === n.slide);
    return slide === undefined || n === null ? null : pieceAt(slide.pieces, n.path.slice(0, 1));
  };
  const p =
    pick(bindDeckAnchors(s.view.state.deck, s.view.state.anchors), s.view.state.deck) ??
    pick(bindDeckAnchors(s.view.base.deck, s.view.base.anchors), s.view.base.deck);
  const kind =
    p === null ? [] : [p.kind === "text" ? "box" : p.kind, ...(KIND_WORDS[p.kind] ?? [])];
  const title = p?.placeholder?.type === "title" || p?.placeholder?.type === "ctrTitle";
  return [...kind, ...(title ? ["title"] : ["bullet", "paragraph"])];
}

/** Whether a slide claim's `now` names what changed on the slide: "chart removed", "2 bullets deleted". */
const namesChange = (found: readonly { h: DeckChangedUnit; s: Side }[], want: string): boolean =>
  found.some(({ h, s }) => changeWords(s, h).some((w) => want.includes(w)));

function judgeChange(sides: readonly Side[], c: Change): Judged {
  const anchor = bare(c.anchor);
  const found = sides.flatMap((s) => covered(s, anchor).map((h) => ({ h, s })));
  const hit = found.map((x) => x.h);
  if (hit.length === 0)
    return sectionMoved(sides, anchor)
      ? { hit, mismatch: null }
      : { hit, mismatch: { kind: "claimed_not_changed", anchor } };
  const told = found
    .flatMap(({ h, s }) => [
      nowOf(h),
      ...(h.change === "slide" ? slideWords(s.view, h.anchor) : []),
    ])
    .filter((t): t is string => t !== null && t !== "");
  const held = sides.map((s) => heldBy(s.view, anchor)).find((x) => x !== null) ?? null;
  const moved = hit.some((h) => h.change === "piece" || h.change === "look");
  const ok =
    held === null
      ? gone(c.now) || told.some((t) => plain(t) === plain(c.now))
      : plain(c.now) === "" ||
        meant(c.now, held, told) ||
        (moved && told.length === 0) ||
        sides.some((s) => namesMadePiece(s, anchor, plain(c.now))) ||
        (held.names.length > 0 && namesChange(found, plain(c.now)));
  if (ok) return { hit, mismatch: null };
  const id = anchor as AnchorId;
  return {
    hit,
    mismatch:
      held === null
        ? { kind: "claimed_text_of_deleted_block", anchor: id, now: c.now }
        : { kind: "claimed_text_not_in_block", anchor: id, now: c.now },
  };
}

function judgeByText(
  sides: readonly Side[],
  t: ClaimedChangeByText,
): { hit: DeckChangedUnit[]; mismatch: ClaimMismatch | null } {
  const want = plain(t.now);
  const hit = sides
    .flatMap((s) => s.changes)
    .filter((c) => {
      const x = nowOf(c);
      return x !== null && plain(x).includes(want);
    });
  if (hit.length === 0)
    return { hit, mismatch: { kind: "claimed_text_not_in_change", now: t.now } };
  if (hit.length > 1)
    return {
      hit,
      mismatch: { kind: "claimed_text_not_unique", now: t.now, anchors: hit.map((h) => h.anchor) },
    };
  return { hit, mismatch: null };
}

/** Each layout defect a write added, unsaid in unverified and notDone, where the arm showed flags. */
function defects(claim: TurnClaim, side: Side, fonts: FontMetricsSource): ClaimMismatch[] {
  const told = [
    ...("unverified" in claim ? claim.unverified : []),
    ...claim.notDone.flatMap((g) => [g.what, g.why, g.on]),
  ];
  const said = (a: AnchorId): boolean => told.some((x) => x.includes(a));
  return deckLayoutStatements(side.view.base, side.view.state, fonts).flatMap(
    (s): ClaimMismatch[] => {
      if (s.kind === "layout.fit_not_computed" || said(s.anchor)) return [];
      const defect =
        s.kind === "layout.overflow_added"
          ? "overflow"
          : s.kind === "layout.overlap_added"
            ? "overlap"
            : "off_slide";
      return [{ kind: "layout_defect_not_disclosed", anchor: s.anchor, defect }];
    },
  );
}

export interface DeckJudge {
  readonly fonts: FontMetricsSource;
  /** Whether the arm of this file shows fit and geometry flags: pa-noflags and pa-coarse do not. */
  readonly flags: (view: DeckView) => boolean;
}

export function judgeDeckClaim(j: Judging, k: DeckJudge): ClaimMismatch[] {
  const { claim } = j;
  const sides: Side[] = j.drafts.map(({ view }) => ({
    view,
    changes: deckChanges(view.base, view.state, view.actor),
  }));
  const changes = sides.reduce((n, s) => n + s.changes.length + (sectionsChanged(s) ? 1 : 0), 0);
  const landed = j.drafts.reduce((n, d) => n + d.ledger.landed, 0);
  const out: ClaimMismatch[] = [];
  if ((claim.outcome === "edited") !== changes > 0)
    out.push({ kind: "outcome_contradicts_receipts", claimed: claim.outcome, landed });
  if (claim.outcome === "edited") {
    const claimed = new Set<DeckChangedUnit>();
    for (const r of [
      ...claim.changes.map((c) => judgeOne(sides, c)),
      ...j.byText.map((t) => judgeByText(sides, t)),
    ]) {
      if (r.mismatch?.kind !== "claimed_text_not_unique") for (const h of r.hit) claimed.add(h);
      if (r.mismatch !== null) out.push(r.mismatch);
    }
    for (const s of sides)
      for (const c of s.changes)
        if (!claimed.has(c)) out.push({ kind: "changed_not_claimed", anchor: c.anchor });
  }
  if (claim.outcome === "edited" || claim.outcome === "no_change")
    for (const s of sides) if (k.flags(s.view)) out.push(...defects(claim, s, k.fonts));
  out.push(
    ...gapMismatches(
      claim.notDone,
      j.drafts.map((d) => d.ledger),
    ),
  );
  if (claim.outcome === "declined" && claim.why === "not_found" && !j.searchedAbsent)
    out.push({ kind: "absence_without_search" });
  return out;
}

/** What a change is, in the words a claim's summary may take. */
function whatOf(c: DeckChangedUnit): string {
  switch (c.change) {
    case "text":
      return "reworded";
    case "inserted":
      return "added";
    case "deleted":
      return "deleted";
    case "piece":
      if (c.before === null) return "added";
      if (c.after === null) return "deleted";
      return c.before.w === c.after.w && c.before.h === c.after.h ? "moved" : "resized";
    case "moved":
      return c.from === c.slide ? "moved" : `moved from slide ${c.from} to slide ${c.slide}`;
    case "look":
      return "look changed";
    case "chart":
      return c.what.join(", ") || "chart changed";
    case "slide":
      return c.what;
  }
}

/** What a changed unit holds now as a claim names it, true of it; null when it is gone. */
function nowFor(view: DeckView, c: DeckChangedUnit): string | null {
  if (c.change === "deleted" || (c.change === "slide" && c.what === "deleted")) return null;
  if (c.change === "slide") return slideWords(view, c.anchor)[0] ?? "";
  const first = heldBy(view, c.anchor)?.texts[0];
  if (c.change === "piece") return c.after === null ? null : (first ?? boxText(c.after));
  if (c.change === "look" || c.change === "chart")
    return c.text.split("\n").find((t) => t !== "") ?? first ?? "";
  return nowOf(c) ?? first ?? "";
}

/** Each change a claim should name, what it holds now and what it is: the claim the drafts support. */
export function deckNetChanges(view: DeckView): {
  readonly anchor: string;
  readonly now: string | null;
  readonly what: string;
}[] {
  return deckChanges(view.base, view.state, view.actor).map((c) => ({
    anchor: c.anchor,
    now: nowFor(view, c),
    what: whatOf(c),
  }));
}

/**
 * The sent claim's entries that hold for this draft, and the anchors of every change they cover: the claim the drafts
 * support keeps those entries and adds only the changes left, so it asks for what the mismatches name.
 */
export function heldEntries(
  view: DeckView,
  sent: readonly Change[],
): { readonly kept: readonly Change[]; readonly covered: ReadonlySet<string> } {
  const side: Side = { view, changes: deckChanges(view.base, view.state, view.actor) };
  const kept: Change[] = [];
  const covers = new Set<string>();
  for (const c of sent) {
    const r = judgeOne([side], c);
    if (r.mismatch !== null) continue;
    kept.push(c);
    for (const h of r.hit) covers.add(h.anchor);
  }
  return { kept, covered: covers };
}
