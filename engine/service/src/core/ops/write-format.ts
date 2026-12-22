// A batch's format plans written: per paragraph, one change of its properties for its style, list and clearing, and
// one rewrite of each run a run format splits, with revision ids in plan order. Each op declares what its block shows
// after the write, for the effect guard.
import type { ApplyContext, FormatEffect } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, RevisionKey } from "@agentic-office/types";
import { styleNumbering, type StyleSheet } from "../styles/index.ts";
import {
  formattedRunProps,
  markFormat,
  paragraphFormat,
  rewriteFormattedRun,
  type ParagraphFormat,
  type RevisionIds,
  type RunFormat,
} from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import type { Named } from "../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../xml/index.ts";
import type { FormatPlan } from "./format-plan.ts";
import type { CharSeg, TextSeg } from "./layout.ts";
import type { Follow } from "./style-copies.ts";
import type { Writer } from "./writer.ts";

export interface FormatWriter {
  readonly ctx: ApplyContext;
  readonly ids: RevisionIds;
  part(part: PartName): { readonly n: Named; readonly splices: XmlSplice[] };
  readonly formatted: FormatEffect[];
  readonly changed: Writer["effect"]["changed"];
  /** The revision keys each op wrote. */
  readonly perOp: Map<OpId, RevisionKey[]>;
}

type Fault = { readonly ok: false; readonly id: string };
type Done = { readonly ok: true } | Fault;

function credit(w: FormatWriter, ops: readonly OpId[], before: number): void {
  const keys = w.ids.keys.slice(before);
  for (const op of ops) w.perOp.set(op, [...(w.perOp.get(op) ?? []), ...keys]);
}

/** The style, list and clearing every plan of one paragraph sets, as one change. */
function merged(
  plans: readonly FormatPlan[],
  sheet: StyleSheet,
  current: string | null,
): ParagraphFormat | null {
  const set = plans.flatMap((p) => (p.paragraph === null ? [] : [p.paragraph]));
  if (set.length === 0) return null;
  let f = set.reduce<ParagraphFormat>((acc, x) => ({ ...acc, ...x }), {});
  if (f.num === null) {
    const style = f.style ?? current ?? sheet.defaultParagraph;
    f = { ...f, styleNumbers: styleNumbering(sheet, style) !== null };
  }
  return f;
}

/** A splice written into `<w:p/>`: the paragraph gains a start and an end tag around it. */
function intoEmpty(n: Named, p: number, splice: XmlSplice): XmlSplice {
  const tag = tokenText(n.t, p);
  const name = tag.slice(1).split(/[\s/>]/u)[0] ?? "w:p";
  return {
    ...elementRange(n.t, p),
    text: `${tag.slice(0, -2).trimEnd()}>${splice.text}</${name}>`,
  };
}

function writeParagraph(
  w: FormatWriter,
  n: Named,
  plans: readonly FormatPlan[],
  sheet: StyleSheet,
): Done {
  const first = plans[0];
  if (first === undefined) return { ok: true };
  const f = merged(plans, sheet, first.para.styleId);
  const out = w.part(first.target.story.story.part).splices;
  const direct = w.ctx.mode === "direct";
  if (f !== null) {
    const before = w.ids.keys.length;
    const r = paragraphFormat(n, first.para.at, f, w.ids, w.ctx.stamp, direct);
    if (!r.ok) return { ok: false, id: `paragraph format ${first.target.anchor}: ${r.why}` };
    out.push(
      n.t.kind[first.para.at] === TOKEN.empty ? intoEmpty(n, first.para.at, r.splice) : r.splice,
    );
    credit(
      w,
      plans.filter((p) => p.paragraph !== null).map((p) => p.op),
      before,
    );
  }
  const cuts = new Map<number, { from: number; to: number; rPr: string }[]>();
  const segs = new Map<number, TextSeg | CharSeg>();
  // An atom's run is formatted whole, once, with every plan's format that reaches it (format-runs.ts).
  const whole = new Map<number, { format: RunFormat; ops: OpId[] }>();
  for (const p of plans) {
    if (p.mark !== null) {
      const before = w.ids.keys.length;
      const r = markFormat(n, p.para.at, p.mark, w.ids, w.ctx.stamp, direct);
      if (!r.ok) return { ok: false, id: `mark format ${p.target.anchor}: ${r.why}` };
      out.push(r.splice);
      credit(w, [p.op], before);
    }
    if (p.runs === null) continue;
    for (const s of p.runs.layout.segments)
      if (s.k === "text" || s.k === "char") segs.set(s.leaf.el, s);
    const before = w.ids.keys.length;
    for (const r of p.runs.runs) {
      if (r.whole === true) {
        const had = whole.get(r.run);
        whole.set(r.run, {
          format: { ...had?.format, ...p.runs.format },
          ops: [...(had?.ops ?? []), p.op],
        });
        continue;
      }
      const rPr = formattedRunProps(n, r.run, p.runs.format, w.ids, w.ctx.stamp, direct, r.text);
      if (!rPr.ok) return { ok: false, id: `run format ${p.target.anchor}: ${rPr.why}` };
      cuts.set(r.run, [
        ...(cuts.get(r.run) ?? []),
        { from: r.from, to: r.to, rPr: rPr.splice.text },
      ]);
    }
    credit(w, [p.op], before);
  }
  for (const [run, x] of whole) {
    const before = w.ids.keys.length;
    const rPr = formattedRunProps(n, run, x.format, w.ids, w.ctx.stamp, direct);
    if (!rPr.ok) return { ok: false, id: `run format ${first.target.anchor}: ${rPr.why}` };
    out.push(rPr.splice);
    credit(w, x.ops, before);
  }
  const at = wAt(n.t, first.para.at);
  for (const [run, list] of [...cuts].sort((a, b) => a[0] - b[0])) {
    const sorted = [...list].sort((a, b) => a.from - b.from);
    out.push({
      ...elementRange(n.t, run),
      text: rewriteFormattedRun(n, at, { run, cuts: sorted }, segs),
    });
  }
  return { ok: true };
}

/**
 * The runs and marks that go along with a style's new face, each as a format of its own, so that tracked mode records
 * it: Word tracks no style. Each of their blocks is declared once.
 */
function writeFollows(w: FormatWriter, p: FormatPlan): void {
  const before = w.ids.keys.length;
  const direct = w.ctx.mode === "direct";
  const touched = new Map<AnchorId, Follow>();
  for (const f of p.follows ?? []) {
    const write = f.mark ? markFormat : formattedRunProps;
    const made = write(f.n, f.el, f.format, w.ids, w.ctx.stamp, direct);
    if (!made.ok) continue;
    w.part(f.part).splices.push(made.splice);
    touched.set(f.anchor, f);
  }
  for (const [anchor, { text, words }] of touched)
    if (words) w.formatted.push({ op: p.op, anchor, what: "run", text });
    else w.changed.push({ op: p.op, anchor, before: text, after: text });
  credit(w, [p.op], before);
}

/** Writes every format plan of the batch, grouped by paragraph, then what goes along with a style's. */
export function writeFormats(
  w: FormatWriter,
  plans: readonly FormatPlan[],
  sheet: StyleSheet,
): Done {
  const byPara = new Map<string, FormatPlan[]>();
  for (const p of plans) {
    const key = `${p.target.story.story.part}|${p.para.at}`;
    byPara.set(key, [...(byPara.get(key) ?? []), p]);
  }
  for (const group of byPara.values()) {
    const first = group[0];
    if (first === undefined) continue;
    const done = writeParagraph(w, first.n, group, sheet);
    if (!done.ok) return done;
  }
  for (const p of plans) writeFollows(w, p);
  for (const p of plans) w.formatted.push({ op: p.op, anchor: p.target.anchor, ...p.declared });
  return { ok: true };
}
