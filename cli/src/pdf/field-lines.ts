// A PDF save's lines for the fields it wrote, in the folder's words: each by its fields.md line, its value before and
// after, and what the form made of it (its format, a total worked out again, a box of one choice unticked with it, a
// copy, a box that cannot show the whole value, a smaller size, a box grown in its cell). receipt.ts puts them after
// its first line.
import type { PdfApplied } from "@agentic-office/contracts";
import { ONE_LAYER } from "@agentic-office/contracts/pdf-view";
import { pagesWord } from "./pages-now.ts";
import type { SaveFacts } from "./receipt.ts";
import { fieldAt } from "./sent-lines.ts";
import { toldAlike, type Line } from "./told-alike.ts";

export const short = (s: string): string => (s.length <= 48 ? s : `${s.slice(0, 47).trimEnd()}…`);
/** A shown value in the folder's words: text in quotes, a box as its word. */
const shown = (v: string): string =>
  v === "empty" || v === "none chosen" ? '""' : v === "not checked" ? "unchecked" : v;

/** The page of a field or a printed place that the same save took out; null where it stayed. */
export function pageGone(f: SaveFacts, anchor: string): number | null {
  const page = f.entries.find((x) => x.anchor === anchor)?.page;
  return page === undefined || f.now === null || f.now.has(page) ? null : page;
}

export function named(f: SaveFacts, anchor: string): string {
  const e = f.entries.find((x) => x.anchor === anchor);
  // A field whose label is uncertain and whose tooltip says other words is named by its tooltip first.
  const name = e?.tooltip === undefined ? short(e?.name ?? anchor) : `${short(e.tooltip)} (printed: ${short(e.name)})`;
  const gone = pageGone(f, anchor);
  const out = gone === null ? "" : `, on ${pagesWord([gone], f.now)}`;
  return `${fieldAt(f, anchor)} ${name}${out}`;
}

export const nameOf =
  (f: SaveFacts) =>
  (anchor: string): string =>
    named(f, anchor);

/** The repairs that change how a value reads: a choice's word or a box's word is the value as written. */
const RESHAPED: ReadonlySet<string> = new Set(["format_applied", "mask_applied", "comb_stripped"]);

const TELL = "say so in your reply";
/** The least text size a filled value reads well at in print: a default, inferred from common fine-print floors. */
const READABLE = 6;

/** How a box grew within its printed cell: "widened" where it is wider, else "grown", and from what to what. */
function grownOf(r: PdfApplied["widened"][number]): { readonly word: string; readonly how: string } {
  const wide =
    r.to > r.from + 0.05 ? `from ${r.from.toFixed(1)} to ${r.to.toFixed(1)} pt wide` : "";
  const tall =
    r.toHeight > r.fromHeight + 0.05
      ? `from ${r.fromHeight.toFixed(1)} to ${r.toHeight.toFixed(1)} pt tall`
      : "";
  return {
    word: wide === "" ? "grown" : "widened",
    how: [wide, tall].filter((x) => x !== "").join(" and "),
  };
}

/**
 * What the form made of one written field, shown as `after`: a repair of the value, a cut, a smaller size. A field
 * left empty draws nothing, so no size or place of a drawn value is said of it. `grownTogether`: the save grew more
 * boxes than this one, which one line after the fields tells of (grownLine).
 */
function fieldNotes(a: PdfApplied, anchor: string, after: string, grownTogether: boolean): string[] {
  const empty = after === '""';
  // The value the file stores where it is not what was typed, and what was typed where the value shows otherwise.
  const repaired = a.notes.flatMap((n) =>
    "note" in n &&
    n.note === "pdf_repaired" &&
    RESHAPED.has(n.rule) &&
    n.stored !== n.sent &&
    n.target.replace(/^\{|\}$/gu, "") === anchor
      ? [`stored as "${n.stored}"${after === `"${short(n.sent)}"` ? "" : `, from "${n.sent}"`}`]
      : [],
  );
  const script = a.notes.some(
    (n) => "note" in n && n.note === "format_not_run" && n.field === anchor,
  )
    ? [
        "its format is a script, which this save did not run: its box shows the value as written, and a viewer that runs the form's scripts may show it otherwise",
      ]
    : [];
  const cut = a.cut.filter((c) => c.anchor === anchor).map((c) => c.what);
  const every = cut.length === 0 ? " in every viewer" : "";
  // A change beyond the value asked for, such as a box set to wrap, is the user's to know, so each one is said. A value
  // a point or more under the text printed level with it says why.
  const beside = a.belowPrinted.find((b) => b.anchor === anchor);
  const level =
    beside === undefined ? "" : `, under the ${beside.printed} pt text printed beside it`;
  const why =
    beside === undefined
      ? ""
      : `${level}: its box, ${beside.width.toFixed(1)} by ${beside.height.toFixed(1)} pt, shows no larger size whole in every viewer`;
  // Each size is said against the form's own, which an earlier save may have stored smaller (r.form).
  const resized = a.resized
    .filter((r) => r.anchor === anchor)
    .map((r) => {
      const form = r.form ?? r.from;
      if (Math.abs(r.to - form) <= 0.05)
        return `text size set back to ${form > 0 ? `the form's ${form} pt` : "automatic, as the form sets it"}${level}`;
      const than =
        form > 0 ? `smaller than the form's ${form} pt` : "in place of the form's automatic size";
      const small =
        r.to < READABLE ? `, below ${READABLE} pt, too small to read well on paper` : "";
      return `drawn at ${r.to} pt to fit${small}, ${than}${why}: ${TELL}`;
    });
  const formSize =
    beside === undefined || resized.length > 0
      ? []
      : [
          `drawn at ${beside.size} pt${beside.automatic ? " (the form's size is automatic)" : " as the form sets it"}${level}`,
        ];
  const wrapped = a.wrapped
    .filter((r) => r.anchor === anchor)
    .map(
      (r) =>
        `a box of one line that no readable size showed it in, now set to wrap: ${r.lines} lines at ${r.size} pt${every}, a change to the form itself: ${TELL}`,
    );
  const widened = a.widened
    .filter((r) => r.anchor === anchor)
    .map((r) => {
      const { word, how } = grownOf(r);
      const shows = `so it shows${every === "" ? " more of it" : every}`;
      return grownTogether
        ? `its box ${word} ${how}, ${shows}`
        : `its box ${word} within the printed cell it sits in, ${how}, ${shows}, a change to the form itself: ${TELL}`;
    });
  // PDFKit (Preview) lays a several-line value out itself from the box's top, whatever the appearance draws; only a
  // value that starts with a line break starts below the words there.
  const under = a.underPrint.some((x) => x === anchor)
    ? [
        "drawn below the words printed in its box; a viewer that lays the value out itself from the box's top, as Preview does, sets its first line over them unless the value starts with \\n",
      ]
    : [];
  const ruled = a.overRules.some((x) => x === anchor)
    ? [
        "drawn between the rules printed across its box; Preview lays the value out itself from the box's top and draws a line of it over one of those rules; a value that starts with \\n starts a line lower there",
      ]
    : [];
  // A box an earlier save changed to fit another value has the form's own size and flags again.
  const restored = a.restored
    .filter((r) => r.anchor === anchor)
    .map((r) =>
      r.line
        ? "its box is one line again, as the form had it"
        : "its box is the size the form gave it again",
    );
  if (empty) return [...repaired, ...script, ...restored, ...widened, ...wrapped];
  return [
    ...repaired,
    ...script,
    ...restored,
    ...widened,
    ...resized,
    ...formSize,
    ...wrapped,
    ...under,
    ...ruled,
    ...cut,
  ];
}

/**
 * The boxes of the written fields grown within their printed cells, said once with their count where there are several,
 * as each field's line says only how its box grew; none where there is one, whose line says it all.
 */
const grownLine = (grown: readonly string[]): string[] =>
  grown.length < 2
    ? []
    : [
        `${grown.length} boxes grown within the printed cells they sit in, as their lines say, a change to the form itself: ${TELL}`,
      ];

export function fillLines(f: SaveFacts, a: PdfApplied): string[] {
  const each: Line[] = [];
  const pageOf = new Map(f.entries.map((e) => [e.anchor, e.page] as const));
  const base = new Map(f.entries.map((e) => [e.anchor, e.value] as const));
  const grown = a.fields.flatMap((x) =>
    !x.skipped && a.widened.some((w) => w.anchor === x.anchor) ? [x.anchor] : [],
  );
  for (const x of a.fields) {
    if (x.skipped) continue;
    const notes = fieldNotes(a, x.anchor, shown(x.after), grown.length > 1);
    const beside: string[] = [];
    for (const s of a.shared.filter((y) => y.of === x.anchor)) {
      const after = shown(s.after);
      if (s.readOnly) beside.push(`  the form copies it to ${named(f, s.anchor)}${f.now === null || f.now.has(s.page) ? ` on ${pagesWord([s.page], f.now)}` : ""}`);
      else if (after.replace(/^"|"$/gu, "") !== (base.get(s.anchor) ?? ""))
        beside.push(`  with it, ${named(f, s.anchor)} is now ${after}`);
    }
    const line = `${named(f, x.anchor)}: ${shown(x.before)} → ${shown(x.after)}${notes.length === 0 ? "" : `; ${notes.join("; ")}`}`;
    const plain = notes.length + beside.length === 0;
    each.push({ text: [line, ...beside].join("\n"), like: plain ? "" : null, page: pageOf.get(x.anchor) ?? 0 });
  }
  const out = [...toldAlike(each, f.now, "fields.md", "filled"), ...grownLine(grown)];
  for (const c of a.computed)
    out.push(`${named(f, c.anchor)}, computed again: ${c.before} → ${c.after}`);
  for (const c of a.notComputed)
    out.push(
      `${named(f, c.anchor)}: the form computes it with a script, which this save did not run: a viewer that runs the form's scripts fills it in, and one that does not shows ${shown(c.shown) === '""' ? "it blank" : shown(c.shown)}`,
    );
  const listed = new Set<string>(a.shared.map((s) => s.anchor));
  for (const x of f.fills.folded.filter((y) => !listed.has(y.item.entry.anchor)))
    out.push(
      `${named(f, x.item.entry.anchor)}: unticked by the tick of fields.md line ${x.with.line}, one choice`,
    );
  const alone = aloneOf(f, a);
  if (alone.length > 0 && a.secondLayer.state !== "taken_out")
    out.push(
      `Kept only in the form's AcroForm layer, since its XFA data has no place for them: ${alone.map((x) => named(f, x)).join("; ")}. Acrobat and Reader draw this form from its XFA layer and will not show them; every other viewer does. The layer stays since the form's own scripts compute or check its values.`,
    );
  return out;
}

/** The written fields a hybrid form's XFA data has no place for. */
export const aloneOf = (f: SaveFacts, a: PdfApplied): string[] =>
  a.fields.flatMap((x) =>
    !x.skipped && f.entries.find((e) => e.anchor === x.anchor)?.prefix.includes(ONE_LAYER) === true
      ? [x.anchor]
      : [],
  );
