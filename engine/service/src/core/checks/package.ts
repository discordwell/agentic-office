// The package and round-trip checks: every part well formed, ids unique, relationships and markers intact, and the
// draft the same after a save and reopen. Each states only what the draft broke and the base did not.
import { constructPackageStatements } from "./constructs.ts";
import type {
  CheckResult,
  CheckStatement,
  DocState,
  OpenLimits,
} from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { openPackage } from "../opc/index.ts";
import { byAnchor, differences, shownStories } from "./blocks.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { factsApart, scan, type Scan } from "./scan.ts";

const result = (check: CheckResult["check"], statements: CheckStatement[]): CheckResult => ({
  check,
  state: statements.length === 0 ? "pass" : "fail",
  statements,
});

function duplicates(base: Scan, draft: Scan): CheckStatement[] {
  const out: CheckStatement[] = [];
  for (const [kind, ids] of draft.ids)
    for (const [id, n] of ids)
      if (n > 1 && (base.ids.get(kind)?.get(id) ?? 0) < n)
        out.push({
          kind: "package.duplicate_id",
          idKind: kind as Extract<CheckStatement, { kind: "package.duplicate_id" }>["idKind"],
          id,
        });
  return out;
}

function added<T>(base: ReadonlySet<T>, draft: ReadonlySet<T>): T[] {
  return [...draft].filter((x) => !base.has(x));
}

/**
 * The part a reopen refusal names: a malformed part's detail starts with "/word/document.xml:", a size refusal's with
 * `entry "word/document.xml"`. One about the whole package names "/", so the statement fits its schema.
 */
function partOf(detail: string): PartName {
  const named = /^(\/[^\s:]+):/u.exec(detail)?.[1] ?? /^entry "([^"]+)"/u.exec(detail)?.[1] ?? "";
  return (named.startsWith("/") ? named : `/${named}`) as PartName;
}

/** The package check over the draft and its saved bytes, which must open again. */
export function checkPackage(
  base: DocState,
  draft: DocState,
  bytes: Uint8Array,
  limits: OpenLimits,
): CheckResult {
  const reopened = openPackage(bytes, limits);
  const constructs = constructPackageStatements(base, draft);
  // What both packages say alike breaks nothing; where the rest does, all of it is scanned, so that the faults come in order.
  const only = factsApart(base.doc, draft.doc);
  const quick = broken(scan(base.doc, only), scan(draft.doc, only), constructs);
  return result("package", [
    ...(reopened.ok ? [] : [{ kind: "package.part_not_well_formed", part: partOf(reopened.refusal.detail) } as const]),
    ...(quick.length === constructs.length ? quick : broken(scan(base.doc), scan(draft.doc), constructs)),
  ]);
}

/** What the draft broke by the scans of both packages, with what is said of its constructs. */
function broken(b: Scan, d: Scan, constructs: readonly CheckStatement[]): CheckStatement[] {
  const out: CheckStatement[] = [];
  for (const part of added(b.unbound, d.unbound))
    out.push({ kind: "package.part_not_well_formed", part });
  out.push(...duplicates(b, d));
  out.push(...constructs);
  for (const k of added(b.broken, d.broken)) {
    const [part, rel] = k.split("|") as [string, string];
    out.push({ kind: "package.broken_relationship", part: part as PartName, rel });
  }
  for (const k of added(b.outOfRange, d.outOfRange)) {
    const [idKind, id] = k.split("|") as ["para" | "durable", string];
    out.push({ kind: "package.id_out_of_range", idKind, id });
  }
  for (const k of added(b.unclosed, d.unclosed)) {
    const [marker, id] = k.split("|") as [string, string];
    out.push({
      kind: "package.marker_unclosed",
      marker: marker as Extract<CheckStatement, { kind: "package.marker_unclosed" }>["marker"],
      id,
    });
  }
  return out;
}

/** Saved bytes, opened again with the draft's anchors, show every block and every revision the draft shows. */
export function checkRoundTrip(
  draft: DocState,
  bytes: Uint8Array,
  limits: OpenLimits,
): CheckResult {
  const reopened = openPackage(bytes, limits);
  const before = shownStories(draft);
  if (!reopened.ok || before === null)
    return { check: "round_trip", state: "silent", statements: [] };
  const again: DocState = { doc: reopened.doc, anchors: draft.anchors };
  const after = shownStories(again);
  const out: CheckStatement[] = differences(byAnchor(before), byAnchor(after ?? []))
    .filter((d) => d.before !== null && d.after?.text !== d.before.text)
    .map((d) => ({ kind: "round_trip.anchor_lost", anchor: d.anchor }));
  const kept = revisionsOf(reopened.doc).byKey;
  for (const e of revisionsOf(draft.doc).entries)
    if (!kept.has(e.key)) out.push({ kind: "round_trip.revision_lost", rev: e.key });
  return result("round_trip", out);
}
