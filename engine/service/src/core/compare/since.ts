// trackedSince: what changed in a Word file since an earlier version, written on the later version as tracked
// revisions under one stamp, as Word's Compare writes them on the revised document. Accepting them gives the later
// version as it is; rejecting them gives the earlier one, but for what no tracked change records, which stays as the
// later version has it and is listed. Text and paragraphs are the redline's (redline.ts), written toward the earlier
// version and turned (turned.ts); rows, a container's last paragraph and formatting are a second pass's
// (since-blocks.ts, since-format.ts). Accepting is checked to give the later version, and, when nothing is listed,
// rejecting to give the earlier one: a result that fails either is a core fault, never returned.
import type {
  CompareRefusal,
  DocState,
  OpenDocument,
  UnwritableKind,
} from "@agentic-office/contracts";
import type { Entropy } from "@agentic-office/ids";
import type { AnchorId, PartName, RevisionKey, TurnStamp } from "@agentic-office/types";
import { mintInitialAnchors } from "../anchors/index.ts";
import { packagePart, replaceParts } from "../opc/index.ts";
import { maxPackageId, RevisionIds } from "../revisions/write/ids.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { child, type Named } from "../wml/index.ts";
import { spliceXml } from "../xml/index.ts";
import { compareDocs, compareSides, type Compared } from "./compare.ts";
import { redline } from "./redline.ts";
import { lastSince, rowsSince } from "./since-blocks.ts";
import { paragraphSince, sectionSince } from "./since-format.ts";
import { Pass } from "./since-pass.ts";
import { turnRevisions } from "./turned.ts";

/** The redline's own stamp, turned to the caller's: no revision of a file carries it. */
const WORK: TurnStamp = { author: "Compare since", date: "2000-01-01T00:00:00Z" };

/** A difference no tracked change records: its kind, the words of its block (null for none), and its part. */
export interface Untracked {
  readonly kind: UnwritableKind;
  readonly words: string | null;
  readonly part: PartName | null;
  readonly detail: string;
}

export interface Since {
  readonly doc: OpenDocument;
  readonly revisions: readonly RevisionKey[];
  readonly untracked: readonly Untracked[];
}
export type SinceOutcome =
  | { readonly ok: true; readonly since: Since }
  | { readonly ok: false; readonly refusal: CompareRefusal };

const fault = (id: string): SinceOutcome => ({ ok: false, refusal: { code: "core_fault", id } });

/** The body story's own w:sectPr, the last section's properties, or -1. */
function lastSect(n: Named): number {
  for (let i = 0; i < n.t.count; i++) if (n.name[i] === "w:body") return child(n, i, "w:sectPr");
  return -1;
}

/** Each pair of blocks whose formatting alone differs, written as format changes. */
function formats(p: Pass, c: Compared): void {
  for (const s of c.stories) {
    if (s.a === null || s.b === null) continue;
    const [nt, na, part] = [s.a.story.named, s.b.story.named, s.a.story.part];
    for (const step of s.steps) {
      if (step.k !== "pair" || !step.formatted) continue;
      const [x, y] = [step.a.block.source, step.b.block.source];
      const done =
        x.k === "p" && y.k === "p" && step.a.cls === "text" && step.a.text === step.b.text
          ? paragraphSince(
              p,
              part,
              { n: nt, wdoc: c.a.view.wdoc, para: x.para },
              { n: na, wdoc: c.b.view.wdoc, para: y.para },
            )
          : x.k === "sect" &&
            y.k === "sect" &&
            sectionSince(p, part, nt, x.para.sect, na, y.para.sect);
      if (done)
        for (const anchor of [step.a.anchor, step.b.anchor])
          if (anchor !== null) p.written.add(anchor);
    }
    if (s.scope === "body")
      p.lastSection = sectionSince(p, part, nt, lastSect(nt), na, lastSect(na));
  }
}

type Second =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      readonly revisions: readonly RevisionKey[];
      readonly untracked: readonly Untracked[];
    }
  | { readonly ok: false; readonly refusal: CompareRefusal };

/** The second pass on `t`, the redline turned: rows, last paragraphs and formatting, and what stays untracked. */
function second(t: DocState, a: DocState, stamp: TurnStamp): Second {
  const r = compareSides(t, a);
  if (!r.ok) return r;
  const c = r.compared;
  const p = new Pass(new RevisionIds(Math.max(maxPackageId(t.doc), maxPackageId(a.doc))), stamp);
  const edges = new Set(
    c.list.unwritable.flatMap((u) =>
      u.kind === "container_edge" && u.before !== null ? [u.before] : [],
    ),
  );
  for (const s of c.stories) {
    rowsSince(p, s, c.a.view.wdoc);
    lastSince(p, s, edges);
  }
  formats(p, c);
  const edits = [...p.splices].map(([part, splices]) => ({
    part: part as PartName,
    text: spliceXml(packagePart(t.doc, part)?.xml?.text ?? "", splices),
  }));
  const written = replaceParts(t.doc, edits);
  if (!written.ok)
    return {
      ok: false,
      refusal: { code: "core_fault", id: `second pass: ${written.refusal.detail}` },
    };
  const words = new Map<string, string>();
  for (const side of [c.a, c.b])
    for (const s of side.stories)
      for (const x of s.items) if (x.anchor !== null) words.set(x.anchor, x.text);
  const covered = (anchor: AnchorId | null): boolean => anchor !== null && p.written.has(anchor);
  const untracked = c.list.unwritable.flatMap((u): Untracked[] => {
    const last = u.kind === "section" && u.before === null && u.after === null;
    if (covered(u.before) || covered(u.after) || (last && p.lastSection)) return [];
    const at = u.before ?? u.after;
    return [
      {
        kind: u.kind,
        words: at === null ? null : (words.get(at) ?? null),
        part: u.part,
        detail: u.detail,
      },
    ];
  });
  return { ok: true, doc: written.doc, revisions: p.ids.keys, untracked };
}

/** Why accepting the revisions does not give `after`, or rejecting them `before` (`both`), or null. */
function checked(
  before: OpenDocument,
  after: OpenDocument,
  state: DocState,
  keys: readonly RevisionKey[],
  both: boolean,
): string | null {
  const same = (x: OpenDocument, y: OpenDocument): boolean => {
    const r = compareDocs({ doc: x, anchors: null }, { doc: y, anchors: null });
    return r.ok && r.list.changes.length === 0;
  };
  try {
    if (!same(acceptRevisions(state, keys).doc, after))
      return "accepting does not give the later version";
    if (both && !same(rejectRevisions(state, keys).doc, before))
      return "rejecting does not give the earlier version";
  } catch (error) {
    return `review: ${error instanceof Error ? error.message : String(error)}`;
  }
  return null;
}

/** `after` with what changed since `before` written as tracked revisions under `stamp`. */
export function trackedSince(
  before: DocState,
  after: DocState,
  stamp: TurnStamp,
  entropy: Entropy,
): SinceOutcome {
  const r = redline(after, { doc: before.doc, anchors: null }, WORK);
  if (!r.ok) return r;
  try {
    const turned =
      r.redline.revisions.length === 0
        ? after.doc
        : turnRevisions(r.redline.state.doc, WORK, stamp);
    const s = second({ doc: turned, anchors: mintInitialAnchors(turned, entropy) }, before, stamp);
    if (!s.ok) return s;
    const revisions = [...r.redline.revisions, ...s.revisions];
    const state = { doc: s.doc, anchors: mintInitialAnchors(s.doc, entropy) };
    const problem = checked(before.doc, after.doc, state, revisions, s.untracked.length === 0);
    if (problem !== null) return fault(problem);
    return { ok: true, since: { doc: s.doc, revisions, untracked: s.untracked } };
  } catch (error) {
    // Two writes over one element (spliceXml's RangeError), or markup the package reader refuses once written.
    return fault(error instanceof Error ? error.message : String(error));
  }
}
