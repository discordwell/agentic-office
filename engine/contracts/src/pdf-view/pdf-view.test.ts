// The PDF renderers through their public entries: ask 1's receipt reproduces its golden byte for byte, and
// every plain result names a field by its full name only.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { callRenderer } from "@agentic-office/tools";
import type { AnchorId, CallId, DraftRev, FileId } from "@agentic-office/types";
import { pdfSurfaceFor } from "../pdf/arms.ts";
import type {
  PageView,
  PdfFacts,
  PdfFindOutput,
  PdfProjection,
  PdfRenderOutput,
  PdfViewSwitches,
} from "../pdf/projection.ts";
import type { PdfApplied } from "../pdf/receipt.ts";
import type { Refused } from "../receipt.ts";
import type { RefusalReason } from "../refusal.ts";
import { renderCard } from "../results/check.ts";
import { renderRefusal, renderWriteResult } from "../results/write.ts";
import { ASK_1_APPLIED, ASK_1_CARD } from "./ask-1.fixture.ts";
import { renderPdfFind } from "./find.ts";
import { renderPdfProjection } from "./read.ts";
import { renderPdfRender } from "./render.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
const PLAIN: PdfViewSwitches = { view: "plain", images: "on_request" };
const MCP = callRenderer(
  "mcp",
  pdfSurfaceFor("pdf", FB, { targets: "anchor", finishWithWrites: false, batchSentence: false })
    .manifests,
);
const golden = (path: string): string =>
  readFileSync(join(import.meta.dirname, "../../../testing/src/fixtures", path), "utf8");
const NAMED = [...ASK_1_APPLIED.fields, ...ASK_1_APPLIED.computed, ...ASK_1_APPLIED.notComputed];
const LABELS = NAMED.flatMap((f) => (f.label === null ? [] : [f.label]));
/** The text with every full name taken out, since a label can be a word of one ("Date" in "...Date[0]"). */
const withoutNames = (text: string): string =>
  NAMED.reduce((t, f) => t.replaceAll(f.fullName, ""), text);

describe("the PDF results", () => {
  it("the receipt of ten fills reads as its golden, outcome first and last", () => {
    expect(`${renderWriteResult(ASK_1_APPLIED, "pdf.fill", 16_000, MCP, FB)}\n`).toBe(
      golden("stormwater-waiver/ask-1.txt"),
    );
  });

  it("a lowered text size shows in every viewer, and on a form with an XFA packet in viewers that draw its fields", () => {
    // Acrobat draws a hybrid form from its XFA template, not from the /DA the fill lowered.
    const anchor = ASK_1_APPLIED.fields[0]?.anchor ?? ("" as AnchorId);
    const resized = [{ anchor, from: 10, to: 7.8 }];
    const lines = (a: PdfApplied): string[] =>
      renderWriteResult(a, "pdf.fill", 16_000, MCP, FB)
        .split("\n")
        .filter((l) => l.startsWith("  text size in "));
    expect({
      hybrid: lines({ ...ASK_1_APPLIED, resized }),
      acroform: lines({ ...ASK_1_APPLIED, resized, secondLayer: { state: "none", fields: 0 } }),
    }).toEqual({
      hybrid: [
        `  text size in {${anchor}} set from 10 pt to 7.8 pt so the whole value shows in viewers that draw the form's fields`,
      ],
      acroform: [
        `  text size in {${anchor}} set from 10 pt to 7.8 pt so the whole value shows in every viewer`,
      ],
    });
  });

  it("a plain receipt and card name every field by its full name and print no label", () => {
    const receipt = renderWriteResult(ASK_1_APPLIED, "pdf.fill", 16_000, MCP, PLAIN);
    const card = renderCard(ASK_1_CARD, PLAIN);
    for (const label of LABELS) {
      expect(withoutNames(receipt)).not.toContain(label);
      expect(withoutNames(card)).not.toContain(label);
    }
    for (const f of ASK_1_APPLIED.fields)
      expect(receipt).toContain(`{${f.anchor}} ${f.fullName}: `);
    expect(renderCard(ASK_1_CARD, FB)).toContain('"1. Property owner name" "Iris Harrowden"');
  });

  it("names a box an earlier write sized that Preview cuts, with its fix, and does not call the form done", () => {
    const what = 'Preview draws it at 11 pt and shows "a new 20-amp", not "circuit."';
    const cut = [{ anchor: "q7k2m9" as AnchorId, what }];
    const text = renderWriteResult({ ...ASK_1_APPLIED, cut }, "pdf.fill", 16_000, MCP, FB);
    expect(text).toContain(`{q7k2m9}, sized by an earlier write: ${what}; fill it empty`);
    expect(text).not.toContain("nothing more to verify");
  });

  it("a tight budget drops proven-unchanged surfaces before any field, and keeps both outcome lines", () => {
    const text = renderWriteResult(ASK_1_APPLIED, "pdf.fill", 1_500, MCP, FB).split("\n");
    expect(text[0]).toMatch(/^APPLIED pdf\.fill · 10 fields/u);
    expect(text.at(-1)).toBe("END applied · draft 1 · use base 1 for your next write");
    expect(text.some((l) => l.startsWith("proven unchanged:"))).toBe(false);
    for (const f of ASK_1_APPLIED.fields)
      expect(text.some((l) => l.startsWith(`{${f.anchor}} `))).toBe(true);
  });

  it("a plain refusal drops the label of a closest field and prints a button's state, not its words", () => {
    const refused = (reason: RefusalReason): Refused => ({
      outcome: "refused",
      written: false,
      call: "c2" as CallId,
      draft: 0 as DraftRev,
      reason,
      changedSinceBase: [],
      turn: {
        draft: 0 as DraftRev,
        landed: 0,
        reverted: 0,
        displaced: [],
        openRefusals: [],
        unknownCalls: [],
      },
      next: "fix_input_and_resend",
      sendInstead: null,
    });
    const closest = renderRefusal(
      refused({
        code: "field_not_found",
        given: "Owner",
        closest: [
          {
            anchor: "cae4zw" as AnchorId,
            label: "1. Property owner name",
            name: "form1[0].P1[0].OwnerName[0]",
          },
        ],
      }),
      "pdf.fill",
      16_000,
      MCP,
      PLAIN,
    );
    expect(closest).toContain("form1[0].P1[0].OwnerName[0]");
    expect(closest).not.toContain("Property owner");
    const choice = renderRefusal(
      refused({
        code: "value_not_a_choice",
        field: "09jsn4" as AnchorId,
        label: "form1[0].P1[0].ApplType[0]",
        sent: "Renter",
        choices: [
          { export: "/0", shown: "Owner" },
          { export: "/1", shown: "Tenant" },
        ],
      }),
      "pdf.fill",
      16_000,
      MCP,
      PLAIN,
    );
    expect(choice).toContain("/0");
    expect(choice).not.toContain("Tenant");
  });

  it("a find hit marks its match in «», and a cut result names the call for the rest", () => {
    const out: PdfFindOutput = {
      doc: "Hearing packet 2026-14.pdf",
      draft: 0 as DraftRev,
      query: '"stormwater fee"',
      total: 3,
      pagesWithHits: 2,
      notSearched: [11, 12],
      hits: [
        {
          hit: "text",
          page: 1,
          block: "u2r7cx" as AnchorId,
          occurrence: 1,
          of: 1,
          line: "…on the proposed stormwater fee in the Board Room…",
          match: { from: 17, to: 31 },
          labels: [],
          covered: false,
        },
      ],
      next: { query: { text: "stormwater fee" }, pages: "2-18" },
    };
    const text = renderPdfFind(out, FB, 16_000, MCP).split("\n");
    expect(text[0]).toBe(
      'FIND "stormwater fee" in "Hearing packet 2026-14.pdf" · draft 0 · 3 matches on 2 pages · pages 11 and 12 are scans and were not searched',
    );
    expect(text[2]).toBe(
      'page 1 · {u2r7cx} · 1 of 1 on page 1 · "…on the proposed «stormwater fee» in the Board Room…"',
    );
    expect(text.at(-1)).toBe(
      'END find · 1 of 3 shown · next: pdf_find {"query":{"text":"stormwater fee"},"pages":"2-18"} · draft 0',
    );
  });

  it("a render legend places each mark in points and names a field by label in fb, by full name in plain", () => {
    const out: PdfRenderOutput = {
      doc: "Stormwater fee waiver application.pdf",
      draft: 0 as DraftRev,
      pages: [
        {
          page: 2,
          png: new Uint8Array(0),
          px: { w: 773, h: 1000 },
          imageTokens: 1031,
          marks: [
            {
              anchor: "xxe706" as AnchorId,
              kind: "field",
              rect: { x0: 248, top: 74, x1: 392, bottom: 130 },
              name: "8. Reason for waiver",
            },
          ],
          substituted: [],
        },
      ],
      next: null,
    };
    const fb = renderPdfRender(out, FB, MCP).legend.split("\n");
    expect(fb[0]).toBe(
      'PAGE 2 of "Stormwater fee waiver application.pdf" · draft 0 · marks: fields',
    );
    expect(fb[1]).toBe('{xxe706} "8. Reason for waiver" at 248, 74 to 392, 130');
    const plain = {
      ...out,
      pages: out.pages.map((p) => ({
        ...p,
        marks: p.marks.map((m) => ({ ...m, name: "form1[0].P2[0].Reason[0]" })),
      })),
    };
    expect(renderPdfRender(plain, PLAIN, MCP).legend).toContain(
      "{xxe706} form1[0].P2[0].Reason[0] at 248, 74",
    );
    // Pages past the fourth are not drawn in silence: the END line names the render of the rest.
    expect(
      renderPdfRender({ ...out, next: { pages: "5-6" } }, FB, MCP)
        .legend.split("\n")
        .at(-1),
    ).toBe(
      'END render · page 2 · marks match pdf_read anchors · one call draws at most four pages · next: pdf_render {"pages":"5-6"}',
    );
  });

  it("a running header and footer the page's blocks leave out print on the page, by their place, with their words", () => {
    const page: PageView = {
      page: 1,
      label: null,
      size: "Letter portrait",
      text: "real",
      blank: false,
      tagged: true,
      fields: 0,
      notes: 0,
      firstLine: "Fellmoor ledger",
      boxes: [],
      stamps: [
        { at: "bottom left", text: "Fellmoor 2031-7", size: 9, running: true },
        { at: "top right", text: "Unconfirmed", size: 9, running: true },
        { at: "centre", text: "SPECIMEN", size: 40, running: true },
      ],
      blocks: [
        {
          anchor: "hb7m2q" as AnchorId,
          kind: "heading",
          tag: "H1",
          place: "top",
          table: null,
          text: "Fellmoor ledger",
          fields: 0,
          covered: [],
        },
      ],
    };
    const p: PdfProjection = {
      read: { pages: "1" },
      facts: {
        doc: "Ledger.pdf",
        file: "file-1" as FileId,
        draft: 0 as DraftRev,
        pageCount: 1,
        sizes: "Letter portrait",
        writeMode: "append",
        compacts: true,
        readOnlyWhy: null,
        text: [{ kind: "real", pages: "1" }],
        signatures: [],
        form: null,
        also: [],
        hidden: [],
        kept: [],
        changedSinceBase: [],
      },
      form: null,
      pages: [page],
      notes: [],
      footer: {
        complete: true,
        fields: null,
        pages: { first: 1, last: 1, of: 1 },
        cut: null,
        next: null,
      },
    };
    const lines = renderPdfProjection(p, FB, 16_000, MCP).split("\n");
    const page1 = lines.slice(lines.findIndex((l) => l.startsWith("page 1 · ")) + 1, -1);
    expect(page1).toEqual([
      "  running header · top right · Unconfirmed",
      "  {hb7m2q} heading H1 · top · Fellmoor ledger",
      "  running footer · bottom left · Fellmoor 2031-7",
      "  stamp · centre · SPECIMEN",
    ]);
  });

  it("a page whose facts count text under a box says so on its line, in the page list and with its blocks", () => {
    const facts: PdfFacts = {
      doc: "Notice.pdf",
      file: "file-1" as FileId,
      draft: 0 as DraftRev,
      pageCount: 2,
      sizes: "Letter portrait",
      writeMode: "append",
      compacts: true,
      readOnlyWhy: null,
      text: [{ kind: "real", pages: "1-2" }],
      signatures: [],
      form: null,
      also: [],
      hidden: [{ fact: "covered_text", page: 2, chars: 11 }],
      kept: [],
      changedSinceBase: [],
    };
    const page = (n: number): PageView => ({
      page: n,
      label: null,
      size: "Letter portrait",
      text: "real",
      blank: false,
      tagged: false,
      fields: 0,
      notes: 0,
      firstLine: "SSN 123-45-6789",
      boxes: [],
      blocks: [
        {
          anchor: `bk${n}aaa` as AnchorId,
          kind: "paragraph",
          tag: null,
          place: "top",
          table: null,
          text: "SSN 123-45-6789",
          fields: 0,
          covered: [],
        },
      ],
    });
    for (const read of [{ part: "pages" }, { part: "blocks" }] as const) {
      const p: PdfProjection = {
        read,
        facts,
        form: null,
        pages: [page(1), page(2)],
        notes: [],
        footer: {
          complete: true,
          fields: null,
          pages: { first: 1, last: 2, of: 2 },
          cut: null,
          next: null,
        },
      };
      const lines = renderPdfProjection(p, FB, 16_000, MCP).split("\n");
      expect(lines.find((l) => l.startsWith("page 2 · "))).toContain("may be covered on it");
      expect(lines.find((l) => l.startsWith("page 1 · "))).not.toContain("covered");
    }
  });
});
