// A length the agent sends: a number is inches, the unit the results print; "2.5cm", "72pt", "1.5in" and "914400emu"
// are converted to whole EMU and the receipt notes the conversion. Anything else is invalid_input with the field's
// path.
import type { DeckReceiptNote, InputIssue } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";

const PER: Readonly<Record<string, number>> = {
  in: 914_400,
  inch: 914_400,
  inches: 914_400,
  '"': 914_400,
  cm: 360_000,
  mm: 36_000,
  pt: 12_700,
  px: 9_525,
  emu: 1,
};

export type LengthRead =
  | { readonly ok: true; readonly emu: Emu; readonly note: DeckReceiptNote | null }
  | { readonly ok: false; readonly issue: InputIssue };

export function lengthOf(value: number | string, field: string): LengthRead {
  if (typeof value === "number")
    return Number.isFinite(value)
      ? { ok: true, emu: Math.round(value * 914_400) as Emu, note: null }
      : bad(field, String(value));
  const m = /^\s*(-?\d+(?:\.\d+)?)\s*([a-z"]*)\s*$/iu.exec(value);
  const per = m === null ? undefined : PER[(m[2] ?? "").toLowerCase() || "in"];
  if (m === null || per === undefined) return bad(field, value);
  const emu = Math.round(Number(m[1]) * per) as Emu;
  return {
    ok: true,
    emu,
    note: {
      note: "deck_repaired",
      rule: "unit_converted",
      field,
      from: value,
      to: `${(emu / 914_400).toFixed(2)} in`,
      anchor: null,
    },
  };
}

function bad(field: string, sent: string): LengthRead {
  return {
    ok: false,
    issue: {
      path: field,
      problem: `"${sent}" is not a length`,
      expected: 'a number of inches, or a string such as "2.5cm", "72pt" or "1.5in"',
      didYouMean: null,
    },
  };
}
