// core/pdf/projection's pure parts through its entry: values shown as their format shows them, page spans, a
// block's place, and a page image that comes back as it went in.
import { describe, expect, it } from "vitest";
import type { FieldModel } from "@agentic-office/contracts";
import { kindText } from "@agentic-office/contracts/pdf-view";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";
import { decodePng, encodePng, fieldLine, formatted, placeOf, spansText } from "./index.ts";

const NO_FLAGS = {
  readOnly: false,
  required: false,
  noExport: false,
  multiline: false,
  comb: false,
  password: false,
  fileSelect: false,
  richText: false,
  editable: false,
  multiSelect: false,
  noToggleToOff: false,
  radiosInUnison: false,
};
/** A drop-down whose first option is blank and chosen, as a list of states often has. */
const STATE: FieldModel = {
  anchor: "wr55tj" as AnchorId,
  ref: "12 0 R" as ObjRef,
  fullName: "State",
  kind: "combo",
  value: { v: "text", text: " " },
  defaultValue: null,
  flags: NO_FLAGS,
  maxLen: null,
  choices: [" ", "AK", "AL"].map((c) => ({ export: c, shown: c })),
  format: null,
  calc: null,
  label: { text: "State", source: "left", sure: true, alsoTooltip: null, hint: null },
  tooltip: null,
  widgets: [],
  lockedBy: [],
  xfaNode: { kind: "none" },
  readersAgree: true,
};

describe("core/pdf/projection", () => {
  it("shows a stored value as its AF format shows it, and a value that does not parse as stored", () => {
    const money = {
      f: "number",
      decimals: 2,
      separators: 0,
      currency: "$",
      negative: "minus",
    } as const;
    expect(formatted("1240.00", money)).toBe("$1,240.00");
    expect(formatted("1240", money)).toBe("$1,240.00");
    expect(formatted("-5", money)).toBe("-$5.00");
    expect(formatted("-5", { ...money, negative: "parens" })).toBe("($5.00)");
    expect(formatted("1234567.5", { ...money, separators: 2, currency: null })).toBe(
      "1.234.567,50",
    );
    expect(formatted("0.5", { f: "percent", decimals: 0 })).toBe("50%");
    expect(formatted("5035550142", { f: "phone" })).toBe("(503) 555-0142");
    expect(formatted("123456789", { f: "ssn" })).toBe("123-45-6789");
    expect(formatted("973011234", { f: "zip4" })).toBe("97301-1234");
    expect(formatted("n/a", money)).toBe("n/a");
    expect(formatted("12/01/2026", { f: "date", pattern: "mm/dd/yyyy" })).toBe("12/01/2026");
  });

  it("writes pages as spans the wire's page syntax reads", () => {
    expect(spansText([1, 2, 3, 5, 7, 8])).toBe("1-3,5,7-8");
    expect(spansText([4])).toBe("4");
    expect(spansText([])).toBe("");
  });

  it("places a box by the fifths of the page its edges fall in", () => {
    expect(placeOf({ x0: 0, top: 10, x1: 9, bottom: 20 }, 792)).toBe("top");
    expect(placeOf({ x0: 0, top: 152.7, x1: 9, bottom: 209.1 }, 792)).toBe("top to upper");
    expect(placeOf({ x0: 0, top: 754, x1: 9, bottom: 761 }, 792)).toBe("bottom");
  });

  it('prints a blank choice as "" among the choices and as the value, so the value never reads as missing', () => {
    const fb = { view: "fb", images: "on_request" } as const;
    const model = { pages: [], signatures: [] } as unknown as PdfModel;
    const line = fieldLine(STATE, model, new Map(), fb);
    expect(kindText(line, fb)).toBe('one of: "", AK, AL (drop-down)');
    expect(line.shown).toBe('""');
  });

  it("decodes the PNG it encodes, pixel for pixel", () => {
    const rgb = new Uint8Array(3 * 4 * 3).map((_, i) => (i * 37) % 256);
    const back = decodePng(encodePng({ width: 4, height: 3, rgb }));
    expect([back.width, back.height]).toEqual([4, 3]);
    expect([...back.rgb]).toEqual([...rgb]);
  });
});
