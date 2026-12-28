// The construct plans of a batch written, beside its text edits (ops/write.ts): each plan in batch order, then each
// run's merged inserts, the ranked offsets, the notes parts, the entries and the registry, so every part is edited
// once. What each wrote is declared in the effect: changed texts by block, inserted note blocks, construct writes.
import type { OpId, RevisionKey } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { registryEdits } from "../opc/index.ts";
import { applyRegions } from "../ops/diff.ts";
import { rewriteRun } from "../revisions/write/runs.ts";
import { wAt } from "../revisions/write/xml.ts";
import { elementRange } from "../xml/index.ts";
import type { EntryPlan } from "./entry.ts";
import type { ConstructState } from "./host.ts";
import type { ConstructPlan } from "./resolve.ts";
import { finishFields, writeField } from "../fields/write.ts";
import { writeAlt } from "./write-alt.ts";
import { writeBookmark } from "./write-bookmark.ts";
import { writeEntries } from "./write-entries.ts";
import { writeBox } from "./write-box.ts";
import { writeChart } from "./write-chart.ts";
import { writeCheck } from "./write-check.ts";
import { writeEquation } from "./write-equation.ts";
import { writeFill } from "./write-fill.ts";
import { finishLinks } from "./write-link.ts";
import { finishNotes, writeNote } from "./write-notes.ts";
import { writePicture } from "./write-picture.ts";
import { finishProperties, writeProperties } from "./write-properties.ts";
import { writeRef } from "./write-reference.ts";
import { writeWrap } from "./write-wrap.ts";

export { ConstructState, type Host } from "./host.ts";
export { linkedParagraphs } from "./write-blocks.ts";
export { withPictures } from "./write-picture.ts";

function finishRuns(s: ConstructState): void {
  for (const part of new Set([...s.runs.keys(), ...s.cuts.keys()])) {
    const { n, splices } = s.host.part(part);
    const segs = s.segs.get(part) ?? new Map();
    const [byRun, cuts] = [s.runs.get(part), s.cuts.get(part)];
    for (const run of new Set([...(byRun?.keys() ?? []), ...(cuts?.keys() ?? [])])) {
      const inserts = [...(byRun?.get(run) ?? [])].sort((a, b) => a.rank - b.rank).map((x) => x.insert);
      const { dels, drop } = cuts?.get(run) ?? { dels: [], drop: false };
      const work = { run, dels, inserts, drop };
      const text = rewriteRun(n, wAt(n.t, run), work, segs, s.host.ids, s.host.ctx.stamp);
      splices.push({ ...elementRange(n.t, run), text });
    }
  }
  for (const [part, list] of s.offsets) {
    const ordered = [...list].sort((a, b) => a.offset - b.offset || a.rank - b.rank);
    s.host
      .part(part)
      .splices.push(...ordered.map((o) => ({ from: o.offset, to: o.offset, text: o.xml })));
  }
}

/**
 * Writes the plans. Returns the edits of parts that are not stories (new parts, entries, relationships, content
 * types), and the revisions each plan wrote.
 */
export function writeConstructs(
  s: ConstructState,
  plans: readonly ConstructPlan[],
): { readonly edits: PartEdit[]; readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]> } {
  const host = s.host;
  const entries: EntryPlan[] = [];
  const perOp = new Map<OpId, RevisionKey[]>();
  for (const plan of plans) {
    const before = host.ids.keys.length;
    if (plan.k === "wrap") writeWrap(s, plan, plan.index);
    else if (plan.k === "bookmark") writeBookmark(s, plan, plan.index);
    else if (plan.k === "note") writeNote(s, plan);
    else if (plan.k === "fill") writeFill(s, plan);
    else if (plan.k === "field") writeField(s, plan);
    else if (plan.k === "check") writeCheck(s, plan);
    else if (plan.k === "alt") writeAlt(s, plan);
    else if (plan.k === "picture") writePicture(s, plan);
    else if (plan.k === "chart") writeChart(s, plan);
    else if (plan.k === "equation") writeEquation(s, plan);
    else if (plan.k === "ref") writeRef(s, plan);
    else if (plan.k === "box") writeBox(s, plan);
    else if (plan.k === "properties") writeProperties(s, plan);
    else if (plan.k !== "style") entries.push(plan);
    perOp.set(plan.op, host.ids.keys.slice(before));
  }
  finishFields(s, plans);
  finishLinks(s);
  finishRuns(s);
  finishNotes(s);
  finishProperties(s);
  writeEntries(s, entries);
  for (const [anchor, c] of s.changed) {
    const regions = [...c.regions].sort((a, b) => a.from - b.from || a.to - b.to);
    host.effect.changed.push({
      op: c.op,
      anchor,
      before: c.before,
      after: applyRegions(c.before, regions),
    });
  }
  return { edits: [...s.fresh, ...registryEdits(host.state.doc, s.registry).edits], perOp };
}
