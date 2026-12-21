// deck_format_runs: doc.format's "run" action on a deck paragraph, cell or one-paragraph piece. A span shorter
// than its paragraph is emphasis, not a look the class holds: it is written on the span's runs, split where it starts
// and ends, never refused with would_depart, and listed on the card. A whole paragraph that would then differ from
// its class is refused unless departure is true. Colours go in as theme references; a hex equal to a theme colour on
// the slide is written as its slot, any other hex is off_theme. Bold or italic that every run of the span already
// shows, by its own look or its style's (a bold title), is no change.
import type { Mark, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DeckFormatRuns, OpId, ThemeSlot } from "@agentic-office/types";
import { A } from "../pml/xml.ts";
import { effectiveRun, masterOf } from "../pml/index.ts";
import { classOfParagraph } from "./class-look.ts";
import { claimBody } from "./claims.ts";
import { FILLS, newEl, RPR_ATTRS, RPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import { pickSpan } from "./expect.ts";
import { quote } from "./marks.ts";
import { paraText, type Item, type Para } from "./para.ts";
import { placed, took } from "./passages.ts";
import { textTarget, type TextTarget } from "./target.ts";
import { paraKey, type Declared, type DeckWork } from "./work.ts";
import { proofed } from "./words.ts";

type CorrectedCall = Extract<RefusalReason, { code: "would_depart" }>["options"][number];

const SLOTS: readonly ThemeSlot[] = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
];
const MAPPED = new Set(["tx1", "bg1", "tx2", "bg2"]);
const HEX = /^#?[0-9a-fA-F]{6}$/u;

type Colour = { readonly ref: string } | { readonly rgb: string };

function distance(a: string, b: string): number {
  const c = (h: string, k: number): number => Number.parseInt(h.slice(k, k + 2), 16);
  return [0, 2, 4].reduce((s, k) => s + (c(a, k) - c(b, k)) ** 2, 0);
}

/** The colour as written: a slot or mapped name as sent, a hex that is a theme colour as its slot. */
function colourOf(
  w: DeckWork,
  t: TextTarget,
  op: DeckFormatRuns,
  index: number,
): { ok: true; c: Colour | null } | { ok: false; reason: RefusalReason } {
  const sent = op.color;
  if (sent === undefined) return { ok: true, c: null };
  if (SLOTS.includes(sent as ThemeSlot) || MAPPED.has(sent)) return { ok: true, c: { ref: sent } };
  if (!HEX.test(sent))
    return {
      ok: false,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: `ops[${index}].color`,
            problem: `"${sent}" is neither a theme slot nor six hex digits`,
            expected: "a theme slot such as accent1, or hex such as 1F4E79",
            didYouMean: null,
          },
        ],
      },
    };
  const rgb = sent.replace("#", "").toUpperCase();
  if (!w.ctx.classes) return { ok: true, c: { rgb } };
  const theme = masterOf(w.state.deck, t.loc.slide)?.theme.colors;
  const slot = SLOTS.find((s) => theme?.[s]?.toUpperCase() === rgb);
  if (slot !== undefined) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "color_as_slot",
      field: `ops[${index}].color`,
      from: sent,
      to: slot,
      anchor: t.anchor,
    });
    return { ok: true, c: { ref: slot } };
  }
  if (op.departure) return { ok: true, c: { rgb } };
  const nearest = SLOTS.map((s) => ({ slot: s, rgb: theme?.[s] ?? "000000" }))
    .sort((a, b) => distance(a.rgb, rgb) - distance(b.rgb, rgb))
    .slice(0, 3);
  const call = (extra: object): CorrectedCall => ({
    tool: "doc.format",
    input: { base: w.ctx.base, formats: [{ ...wire(op), ...extra }] },
  });
  return {
    ok: false,
    reason: {
      code: "off_theme",
      anchor: t.anchor,
      what: "color",
      sent,
      nearest,
      options: [...nearest.map((n) => call({ color: n.slot })), call({ departure: true })],
    },
  };
}

/** The op as doc.format's wire sends it, for a corrected call. */
function wire(op: DeckFormatRuns): Record<string, unknown> {
  const { op: _op, departure, ...rest } = op;
  return { action: "run", ...rest, ...(departure ? { departure } : {}) };
}

/** The run with the format's values set: weights and lines as attributes, a colour as its only fill. */
function formatted(rPr: El | null, op: DeckFormatRuns, c: Colour | null, pfx: string): El {
  let out = proofed(rPr) ?? newEl(`${pfx}rPr`);
  if (op.bold !== undefined) out = withAttr(out, "b", op.bold ? "1" : "0", RPR_ATTRS);
  if (op.italic !== undefined) out = withAttr(out, "i", op.italic ? "1" : "0", RPR_ATTRS);
  if (op.underline !== undefined)
    out = withAttr(out, "u", op.underline ? "sng" : "none", RPR_ATTRS);
  if (op.strike !== undefined)
    out = withAttr(out, "strike", op.strike ? "sngStrike" : "noStrike", RPR_ATTRS);
  if (op.script !== undefined)
    out = withAttr(
      out,
      "baseline",
      op.script === "superscript" ? "30000" : op.script === "subscript" ? "-25000" : "0",
      RPR_ATTRS,
    );
  if (c !== null) {
    const inner =
      "ref" in c ? `<${pfx}schemeClr val="${c.ref}"/>` : `<${pfx}srgbClr val="${c.rgb}"/>`;
    out = withKid(
      out,
      FILLS,
      A,
      { local: "solidFill", xml: `<${pfx}solidFill>${inner}</${pfx}solidFill>` },
      RPR_KIDS,
    );
  }
  return out;
}

/** The paragraph with its runs split at `from` and `to`, and the runs inside formatted. */
export function formatSpan(p: Para, from: number, to: number, f: (rPr: El | null) => El): Para {
  const items: Item[] = [];
  let at = 0;
  for (const x of p.items) {
    const a = at;
    const b = at + x.text.length;
    at = b;
    if (x.kind !== "run" || b <= from || a >= to || x.text === "") {
      items.push(x);
      continue;
    }
    const cut = [Math.max(a, from), Math.min(b, to)] as const;
    const piece = (s: number, e: number, rPr: El | null): Item => ({
      kind: "run",
      rPr,
      text: x.text.slice(s - a, e - a),
      raw: null,
      index: x.index,
    });
    if (cut[0] > a) items.push(piece(a, cut[0], proofed(x.rPr)));
    items.push(piece(cut[0], cut[1], f(x.rPr)));
    if (cut[1] < b) items.push(piece(cut[1], b, proofed(x.rPr)));
  }
  return { ...p, items };
}

/** On a whole paragraph: the first class value the format would change, as would_depart states it. */
function departs(
  w: DeckWork,
  t: TextTarget,
  op: DeckFormatRuns,
  c: Colour | null,
): RefusalReason | null {
  if (!w.ctx.classes || op.departure) return null;
  const cls = classOfParagraph(w, t.loc, t.p);
  if (cls === null) return null;
  const diffs: [string, string, string][] = [];
  if (op.bold !== undefined && cls.look.bold !== undefined && cls.look.bold !== op.bold)
    diffs.push(["bold", String(op.bold), String(cls.look.bold)]);
  if (op.italic !== undefined && cls.look.italic !== undefined && cls.look.italic !== op.italic)
    diffs.push(["italic", String(op.italic), String(cls.look.italic)]);
  const classColour = cls.look.color?.ref ?? cls.look.color?.rgb;
  const sent = c === null ? undefined : "ref" in c ? c.ref : c.rgb;
  if (
    sent !== undefined &&
    classColour !== undefined &&
    sent.toUpperCase() !== classColour.toUpperCase()
  )
    diffs.push(["color", sent, classColour]);
  const first = diffs[0];
  if (first === undefined) return null;
  const [prop, value, classValue] = first;
  const set = prop === "color" ? { color: value } : { [prop]: value === "true" };
  return {
    code: "would_depart",
    anchor: t.anchor,
    klass: cls.id,
    prop,
    sent: value,
    classValue,
    members: cls.slides,
    options: [
      {
        tool: "deck.style",
        input: { base: w.ctx.base, ops: [{ set, targets: [{ class: cls.id }] }] },
      },
      {
        tool: "doc.format",
        input: { base: w.ctx.base, formats: [{ ...wire(op), departure: true }] },
      },
    ],
  };
}

/** The model run of each text run the span covers; null for one the model does not read. */
function runsIn(
  items: readonly Item[],
  span: { readonly from: number; readonly to: number },
): (number | null)[] {
  const out: (number | null)[] = [];
  let at = 0;
  for (const x of items) {
    const [a, b] = [at, at + x.text.length];
    at = b;
    if (x.kind === "run" && x.text !== "" && b > span.from && a < span.to) out.push(x.index);
  }
  return out;
}

/**
 * The op less the bold and italic that every one of the span's runs already shows, its own or by its look (a title
 * whose style is bold): it asks nothing of those, so they are no change.
 */
function asked(
  w: DeckWork,
  t: TextTarget,
  runs: readonly (number | null)[],
  op: DeckFormatRuns,
): DeckFormatRuns {
  if (runs.length === 0 || runs.includes(null)) return op;
  const looks = runs.map((r) => effectiveRun(w.state.deck, t.loc.slide, t.loc.at, t.p, r ?? 0));
  const shown = (m: "bold" | "italic"): boolean =>
    looks.every((l) => !l.notComputed.includes(m) && l[m] === op[m]);
  const { bold, italic, ...rest } = op;
  return {
    ...rest,
    ...(bold === undefined || shown("bold") ? {} : { bold }),
    ...(italic === undefined || shown("italic") ? {} : { italic }),
  };
}

const MARKS = (op: DeckFormatRuns): string =>
  [
    op.bold === true && "bold",
    op.italic === true && "italic",
    op.underline === true && "underline",
    op.strike === true && "strike",
    op.script,
    op.color,
  ]
    .filter((x) => typeof x === "string" && x !== "")
    .join(", ");

export function planFormat(
  w: DeckWork,
  op: DeckFormatRuns,
  index: number,
  id: OpId,
): RefusalReason | null {
  const q = op.expect === undefined ? null : quote(op.expect, `ops[${index}].expect`);
  if (q !== null && !q.ok) return q.reason;
  const t = textTarget(w, op.anchor, {
    expect: q?.text ?? "",
    occurrence: op.occurrence,
    exact: op.exact === true,
  });
  if (!t.ok) return t.reason;
  const { target, occurrence } = t.value;
  const body = claimBody(w, target.loc, index, target.anchor);
  if (body !== null) return body;
  const key = paraKey(target.loc, target.p);
  const slot = w.body(target.loc).at(target.p);
  const text = paraText(slot.para);
  let span = { from: 0, to: text.length };
  if (q !== null) {
    const picked = pickSpan(
      text,
      q.text,
      { exact: op.exact === true, occurrence, anchor: target.anchor, index },
      w.bound,
    );
    if (!picked.ok) return picked.reason;
    span = picked.span;
  }
  const at = placed(w, { key, kind: "format", anchor: target.anchor }, span, index);
  if (!at.ok) return at.reason;
  const colour = colourOf(w, target, op, index);
  if (!colour.ok) return colour.reason;
  const ask = asked(w, target, runsIn(slot.para.items, span), op);
  const whole = span.from === 0 && span.to === text.length;
  if (whole) {
    const d = departs(w, target, ask, colour.c);
    if (d !== null) return d;
  }
  let changes = 0;
  const next = formatSpan(slot.para, span.from, span.to, (rPr) => {
    const f = formatted(rPr, ask, colour.c, slot.para.pfx);
    if (JSON.stringify(f) !== JSON.stringify(proofed(rPr) ?? newEl(`${slot.para.pfx}rPr`)))
      changes++;
    return f;
  });
  if (changes === 0) return { code: "no_change", index, why: "already_formatted" };
  w.body(target.loc).write(slot, next, id);
  took(w, key, "format", text, { ...span, op: index, words: text.slice(span.from, span.to) });
  w.facts.formats.push({
    op: id,
    anchor: target.anchor,
    text: text.slice(span.from, span.to),
    set: MARKS(ask),
  });
  const marks = { ...span, set: marksSet(ask), ...(colour.c === null ? {} : { color: colour.c }) };
  w.declare({
    op: id,
    anchor: target.anchor,
    kind: target.kind,
    text,
    box: null,
    marks: [...earlierMarks(w, target.anchor), marks],
  });
  return null;
}

/** The spans earlier formats of the paragraph declared: each stays, so the written draft is checked for every one. */
function earlierMarks(w: DeckWork, anchor: AnchorId): NonNullable<Declared["marks"]> {
  return w.facts.declared.find((d) => d.anchor === anchor)?.marks ?? [];
}

/** The line marks the op turns on or off; a colour is no mark, and declared.ts checks it on its own. */
function marksSet(op: DeckFormatRuns): [Mark, boolean][] {
  const out: [Mark, boolean][] = [];
  if (op.bold !== undefined) out.push(["b", op.bold]);
  if (op.italic !== undefined) out.push(["i", op.italic]);
  if (op.underline !== undefined) out.push(["u", op.underline]);
  if (op.strike !== undefined) out.push(["s", op.strike]);
  if (op.script !== undefined)
    out.push(["sup", op.script === "superscript"], ["sub", op.script === "subscript"]);
  return out;
}
