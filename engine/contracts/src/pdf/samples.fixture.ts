// One drawn reason of each PDF refusal code, for the renderers' properties (results/samples.fixture.ts).
import type { CorrectedCall } from "@agentic-office/tools";
import type { AnchorId, DraftRev, SigKey } from "@agentic-office/types";
import type { PdfRefusal } from "./refusal.ts";

type Rnd = () => number;
type Table = { readonly [K in PdfRefusal["code"]]: () => Extract<PdfRefusal, { code: K }> };

const ANCHORS = ["k7m2qx", "s8d1jn", "a6w1gk", "b7b2nq", "m9b4tr", "t7j3mx"] as const;
const pick = <T>(rnd: Rnd, xs: readonly T[]): T => xs[Math.floor(rnd() * xs.length)] as T;
const anchor = (rnd: Rnd): AnchorId => pick(rnd, ANCHORS) as AnchorId;
const label = (rnd: Rnd): string | null => pick(rnd, [null, "3. Parcel number", "7a. Wages"]);
const fill = (field: string, value: string): CorrectedCall => ({
  tool: "pdf.fill",
  input: { base: 1, fields: [{ field, value }] },
});
const rect = { x0: 72, top: 410, x1: 300, bottom: 428 };

export function pdfReasons(rnd: Rnd): Table {
  const a = anchor(rnd);
  const b = anchor(rnd);
  const l = label(rnd);
  return {
    page_not_found: () => ({ code: "page_not_found", given: "p19", pages: 18, didYouMean: "18" }),
    page_shifted: () => ({
      code: "page_shifted",
      page: 17,
      base: 0 as DraftRev,
      current: 1 as DraftRev,
      readings: [
        { page: 17, firstLine: "Certificate of service", call: fill(a, "x") },
        { page: 1, firstLine: "Notice of public hearing", call: fill(b, "y") },
      ],
    }),
    field_not_found: () => ({
      code: "field_not_found",
      given: "k7m2qy",
      closest: [{ anchor: a, label: l, name: "form1[0].P1[0].OwnerName[0]" }],
    }),
    field_label_not_found: () => ({
      code: "field_label_not_found",
      label: "Evening phone",
      closest: [{ anchor: a, label: "5. Daytime phone" }],
    }),
    field_label_ambiguous: () => ({
      code: "field_label_ambiguous",
      label: "Total",
      matches: [
        { anchor: a, label: "7c. Total", section: "Part 2", page: 1 },
        { anchor: b, label: "Total due", section: null, page: 2 },
      ],
    }),
    field_value_mismatch: () => ({
      code: "field_value_mismatch",
      target: b,
      label: l,
      expect: "$1,240.00",
      now: "$600.00",
      holders: rnd() < 0.5 ? [] : [{ anchor: a, label: "7a. Wages" }],
    }),
    expect_needed: () => ({ code: "expect_needed", field: a, label: l, now: "Dana Whitfield" }),
    value_not_a_choice: () => ({
      code: "value_not_a_choice",
      field: a,
      label: l,
      sent: "Retired",
      choices: [
        { export: "LI", shown: "Low income" },
        { export: "SR", shown: "Senior" },
      ],
    }),
    value_format: () => ({
      code: "value_format",
      field: a,
      label: l,
      format: "dd-mmm-yyyy",
      sent: "03/04/2027",
      readings: rnd() < 0.5 ? [] : [fill(a, "03-Apr-2027"), fill(a, "04-Mar-2027")],
      example: "01-Dec-2026",
    }),
    value_too_long: () => ({ code: "value_too_long", field: a, label: l, max: 5, got: 7 }),
    font_lacks_characters: () => ({
      code: "font_lacks_characters",
      target: a,
      label: l,
      font: "Helv",
      chars: ["ễ", "ị"],
      sent: "Nguyễn Thị Hà",
    }),
    read_only_field: () => ({
      code: "read_only_field",
      field: a,
      label: l,
      why: pick(rnd, ["flag", "signature", "button", "rich_text"] as const),
    }),
    calculated_field: () => ({
      code: "calculated_field",
      field: a,
      label: l,
      from: rnd() < 0.5 ? "script" : [a, b],
    }),
    field_locked: () => ({ code: "field_locked", field: a, by: "41" as SigKey, signer: null }),
    xfa_unbound: () => ({
      code: "xfa_unbound",
      fields: [a],
      why: "a bind ref the rules do not read",
    }),
    readers_disagree: () => ({
      code: "readers_disagree",
      field: a,
      pdfium: "12",
      objects: "12.00",
    }),
    signature_forbids: () => ({
      code: "signature_forbids",
      family: pick(rnd, ["fill", "annotate", "pages"] as const),
      by: "38" as SigKey,
      kind: "certification",
      signer: "Marlow County Clerk (test)",
      rule: pick(rnd, ["docmdp_1", "docmdp_2"] as const),
      allows: rnd() < 0.5 ? [] : ["fill"],
    }),
    file_read_only: () => ({ code: "file_read_only", why: "portfolio" }),
    quote_not_found: () => ({
      code: "quote_not_found",
      quote: "14 Janury 2027",
      page: 1,
      closest: [{ page: 1, line: "on 14 January 2027 at 6 pm", differs: "at character 8" }],
      onPages: [3],
    }),
    quote_ambiguous: () => ({
      code: "quote_ambiguous",
      quote: "stormwater fee",
      matches: [{ page: 3, block: a, occurrence: 1, context: "Ordinance 2026-31. Stormwater fee" }],
    }),
    no_text_layer: () => ({ code: "no_text_layer", page: 11, kind: "scanned" }),
    pdfa_forbids: () => ({
      code: "pdfa_forbids",
      part: "PDF/A-1b",
      what: "transparency",
      rule: "6.4",
    }),
    not_a_note: () => ({ code: "not_a_note", note: a, kind: "link" }),
    foreign_note: () => ({
      code: "foreign_note",
      note: a,
      author: "Legal",
      reply: {
        tool: "pdf.annotate",
        input: {
          base: 1,
          items: [{ note: "Checked.", at: { text: "Check the date", page: "1" } }],
        },
      },
    }),
    field_names_collide: () => ({
      code: "field_names_collide",
      names: ["Name"],
      withPrefix: { tool: "pdf.assemble", input: { to: "Both.pdf", from: [{ prefix: "a." }] } },
    }),
    last_page: () => ({ code: "last_page" }),
    links_would_break: () => ({
      code: "links_would_break",
      pages: [6],
      holders: [{ kind: "bookmark", what: "Exhibit A", anchor: b }],
    }),
    area_outside_page: () => ({
      code: "area_outside_page",
      page: 11,
      rect,
      crop: { x0: 0, top: 0, x1: 612, bottom: 792 },
    }),
    text_does_not_fit: () => ({
      code: "text_does_not_fit",
      quote: "Janaury",
      font: "Times New Roman",
      size: 11,
      oldWidth: 37.9,
      newWidth: 93.2,
      room: 41,
    }),
    font_forbids_edit: () => ({ code: "font_forbids_edit", font: "Frutiger", fsType: 2 }),
    text_not_editable: () => ({ code: "text_not_editable", quote: "Exhibit", why: "type3" }),
  };
}
