// The header lines X-A and X-B share: the workbook line, the data notice, the person's changes since the
// base, the values line, the names, the kept parts and the hidden facts. The styles line is X-A's alone, and the
// arm turns it off.
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { HiddenFact } from "../sheet/model-values.ts";
import type { WorkbookHeader } from "../sheet/projection.ts";
import { DATA_NOTICE } from "../view/lines.ts";
import { plural } from "./cells.ts";

const LISTED = 8;

/** The first `LISTED` items, then "and N more". */
export function capped(items: readonly string[], sep = ", "): string {
  const shown = items.slice(0, LISTED);
  const more = items.length - shown.length;
  return more > 0 ? `${shown.join(sep)}${sep}and ${more} more` : shown.join(sep);
}

export function workbookLine(h: WorkbookHeader): string {
  return `WORKBOOK "${h.doc}" · draft ${h.draft} · ${plural(h.sheets.length, "sheet")} · your edits are kept at once; the user can undo the turn`;
}

const VERBS = { text: "changed", inserted: "added", deleted: "removed" } as const;

/** One line per cell a person changed since the agent's base. */
export function changedLines(h: WorkbookHeader): string[] {
  return h.changedSinceBase.flatMap((note) =>
    note.blocks.map((b) => {
      const now = b.now === null ? "" : `, now: ${b.now}`;
      return `changed since your base: ${note.actor.author} ${VERBS[b.change]} ${b.anchor}${now}`;
    }),
  );
}

export function valuesLine(h: WorkbookHeader): string {
  const e = h.engine;
  if (e.state === "not_computed")
    return "values: as Excel last saved them; this workbook's formulas are not computed here";
  const agree =
    e.formulas === 0
      ? "no formula cells"
      : `the engine agrees with Excel on ${e.agreed} of ${plural(e.formulas, "formula cell")}`;
  const untrusted = e.untrusted.length === 0 ? "" : ` · not computed here: ${capped(e.untrusted)}`;
  return `values: as Excel last saved them, recalculated after each of your writes · ${agree}${untrusted}`;
}

function hiddenItem(f: HiddenFact): string {
  switch (f.kind) {
    case "hidden_sheet":
      return `sheet "${f.sheet}" is ${f.state === "veryHidden" ? "very hidden" : "hidden"} (${plural(f.cells, "cell")})`;
    case "hidden_lines": {
      const lines = f.lines.map((n) => (f.axis === "row" ? String(n) : columnLetters(n)));
      return `${f.axis === "row" ? "rows" : "columns"} ${capped(lines)} hidden on ${f.sheet}`;
    }
    case "white_text": {
      const cells = f.cells.map((c) =>
        formatA1({ top: c.row, left: c.col, bottom: c.row, right: c.col }, null),
      );
      return `text the colour of its fill on ${f.sheet}: ${capped(cells)}`;
    }
    case "hidden_name":
      return `hidden name ${f.name}`;
    case "external_link":
      return `external link to ${f.target}`;
    case "macros":
      return `macros in ${f.part}, never run`;
  }
}

/** The lines after the workbook line that a map prints in both views; `styles` adds X-A's classes line. */
export function mapHeaderLines(h: WorkbookHeader, styles: boolean): string[] {
  const out = [DATA_NOTICE, ...changedLines(h), valuesLine(h)];
  if (h.names.length > 0)
    out.push(
      `names: ${capped(
        h.names.map((n) => `${n.name} = ${n.refersTo}${n.shows === null ? "" : ` (${n.shows})`}`),
        " · ",
      )}`,
    );
  if (h.kept.length > 0)
    out.push(
      `kept as is: ${capped(
        h.kept.map(
          (k) =>
            `${k.description} (${k.onStructuralEdit === "shifted" ? "moves with inserted rows" : "an insert or delete that moves its cells is refused"})`,
        ),
        " · ",
      )}`,
    );
  // Every hidden fact prints, uncapped: text a person cannot see is where an instruction hides.
  if (h.hidden.length > 0) out.push(`hidden: ${h.hidden.map(hiddenItem).join(" · ")}`);
  const classes = stylesLine(h);
  if (styles && classes !== null) out.push(classes);
  return out;
}

export function stylesLine(h: WorkbookHeader): string | null {
  return h.classes.length === 0
    ? null
    : `styles: ${h.classes.map((c) => `${c.id} ${c.label}`).join(" · ")}`;
}
