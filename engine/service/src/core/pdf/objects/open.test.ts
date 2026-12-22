import { describe, expect, test, vi } from "vitest";
import { PDFContext, PDFDocument } from "@cantoo/pdf-lib";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { fileKind } from "./kind.ts";
import { openObjects, openPdfFile } from "./open.ts";
import { buildPdf, formObjects } from "./testing/build.ts";
import { keyOf, pdfArray, pdfDict, pdfLatin1, pdfName, pdfNum, withKey } from "./value.ts";

const ref = (text: string): ObjRef => text as ObjRef;
const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));
const LIMITS = { bytes: 150_000_000, pages: 3_000, objects: 2_000_000, openMs: 20_000 };
const PAGES = [
  { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>" },
];

/** An engine that counts what it is asked, and answers as told. */
function countingEngine(answer: "open" | "deadline"): PdfEngine & { readonly calls: number[] } {
  const calls: number[] = [];
  const doc: EngineDoc = {
    pageCount: 1,
    chars: () => Promise.resolve([]),
    objects: () => Promise.resolve([]),
    formFields: () => Promise.resolve([]),
    annots: () => Promise.resolve([]),
    render: () => Promise.resolve(new Uint8Array(0)),
    close: () => undefined,
  };
  return {
    calls,
    open(bytes) {
      calls.push(bytes.length);
      return Promise.resolve(answer === "open" ? doc : { refused: "deadline" as const });
    },
  };
}

describe("a refusal at open", () => {
  test.each([
    ["a direct dictionary", "/Encrypt << /Filter /Standard /V 4 /R 4 /P -3904 /Length 128 >>", []],
    [
      "a reference",
      "/Encrypt 4 0 R",
      [{ num: 4, body: "<< /Filter /Standard /V 5 /R 6 /P -1028 >>" }],
    ],
  ])(
    "names the handler of an encrypted file whose trailer holds %s, and no library or engine reads it",
    async (_, trailer, extra) => {
      const bytes = buildPdf([...PAGES, ...extra], `/Root 1 0 R /ID [<00><00>] ${trailer}`);
      const load = vi.spyOn(PDFDocument, "load");
      const engine = countingEngine("open");
      const opened = await openPdfFile(bytes, engine, LIMITS);
      expect({
        refusal: opened.ok ? null : opened.refusal,
        load: load.mock.calls.length,
        engine: engine.calls.length,
      }).toEqual({
        refusal:
          extra.length === 0
            ? {
                reason: "encrypted",
                case: "damaged",
                handler: "Standard",
                revision: 4,
                permissions: -3904,
              }
            : {
                reason: "encrypted",
                case: "revision",
                handler: "Standard",
                revision: 6,
                permissions: -1028,
              },
        load: 0,
        engine: 0,
      });
    },
  );

  test("finds /Encrypt by scanning when the chain cannot be walked", async () => {
    const bytes = latin1(
      "%PDF-1.4\n1 0 obj << /Type /Catalog >> endobj\ntrailer << /Root 1 0 R /Encrypt << /Filter /Standard /R 3 /P -44 >> >>\n",
    );
    expect(await openObjects(bytes, LIMITS)).toEqual({
      ok: false,
      refusal: {
        reason: "encrypted",
        case: "rc4",
        handler: "Standard",
        revision: 3,
        permissions: -44,
      },
    });
  });

  test.each([
    ["not_pdf", latin1("PK\u0003\u0004 not a pdf"), LIMITS],
    ["too_large", buildPdf(PAGES, "/Root 1 0 R"), { ...LIMITS, bytes: 100 }],
    ["too_large", buildPdf(PAGES, "/Root 1 0 R"), { ...LIMITS, pages: 0 }],
    ["too_large", buildPdf(PAGES, "/Root 1 0 R"), { ...LIMITS, objects: 3 }],
    ["malformed", buildPdf(PAGES, "/Info 2 0 R"), LIMITS],
  ])("is %s with its detail", async (reason, bytes, limits) => {
    const opened = await openObjects(bytes, limits);
    expect(opened.ok ? null : opened.refusal.reason).toBe(reason);
  });

  test("past PDFium's open deadline is engine_deadline", async () => {
    const engine = countingEngine("deadline");
    const opened = await openPdfFile(buildPdf(PAGES, "/Root 1 0 R"), engine, LIMITS);
    expect({
      reason: opened.ok ? null : opened.refusal.reason,
      calls: engine.calls.length,
    }).toEqual({
      reason: "engine_deadline",
      calls: 1,
    });
  });
});

describe("the file's kind", () => {
  const withForm = (form: string) => [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm 4 0 R >>" },
    ...PAGES.slice(1),
    { num: 4, body: form },
    { num: 5, body: "<< /Length 0 >>\nstream\n\nendstream" },
  ];
  test.each([
    ["document", withForm("<< /Fields [] >>")],
    [
      "document",
      withForm("<< /Fields [6 0 R] /XFA [(datasets) 5 0 R] >>").concat([
        { num: 6, body: "<< /T (a) >>" },
      ]),
    ],
    ["xfa_dynamic", withForm("<< /Fields [] /XFA [(template) 5 0 R] >>")],
    [
      "portfolio",
      [{ num: 1, body: "<< /Type /Catalog /Pages 2 0 R /Collection << >> >>" }, ...PAGES.slice(1)],
    ],
  ])("is %s", async (kind, objects) => {
    const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"), LIMITS);
    expect(opened.ok ? fileKind(opened.doc) : opened.refusal).toBe(kind);
  });
});

describe("an object's body", () => {
  test("is the one at its chain entry's offset, not a definition after the last section", async () => {
    const listed = buildPdf([...PAGES, { num: 4, body: "(first)" }], "/Root 1 0 R");
    const bytes = Uint8Array.from([...listed, ...latin1("4 0 obj\n(stray)\nendobj\n")]);
    const opened = await openObjects(bytes, LIMITS);
    if (!opened.ok) throw new Error("did not open");
    expect({
      repaired: opened.doc.xref.repaired,
      four: opened.doc.get(ref("4 0")),
    }).toEqual({ repaired: false, four: pdfLatin1("first") });
  });
});

describe("a value written and read again", () => {
  test("keeps names, strings and numbers that need escaping", async () => {
    const opened = await openObjects(buildPdf(formObjects("Ada"), "/Root 1 0 R"), LIMITS);
    if (!opened.ok) throw new Error("did not open");
    const odd = pdfDict([
      ["A#B C/D", pdfName("x y#z")],
      ["S", pdfLatin1("(open\\ \r\n) é")],
      ["N", pdfArray([pdfNum(0.000001), pdfNum(-12.5), pdfNum(3e21)])],
    ]);
    const field = withKey(opened.doc.get(ref("4 0")) ?? odd, "Odd", odd);
    const next = await openObjects(
      opened.doc.append([{ ref: ref("4 0"), value: field, why: "fill" }]).bytes,
      LIMITS,
    );
    if (!next.ok) throw new Error("did not reopen");
    expect(keyOf(next.doc.get(ref("4 0")), "Odd")).toEqual(odd);
  });
});

test("decodes a stream without a search of the file's other objects", async () => {
  const drawing = { num: 4, body: "<< /BBox [0 0 90 20] /Length 9 >>\nstream\n0 0 m 0 l\nendstream" };
  const opened = await openObjects(buildPdf([...PAGES, drawing], "/Root 1 0 R"), LIMITS);
  if (!opened.ok) throw new Error("did not open");
  const sought = vi.spyOn(PDFContext.prototype, "findContainingIndirectObject");
  expect(opened.doc.decoded(ref("4 0"))).toEqual(latin1("0 0 m 0 l"));
  expect(sought).not.toHaveBeenCalled();
});
