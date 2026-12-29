// The objects of a PDF: every way a file lists them is read, what an update writes comes after the bytes as they were
// and changes nothing it was not asked for, and a file that cannot be read is refused with why.
import { zlibSync } from "fflate";
import { expect, test } from "vitest";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { opened } from "../testing/form.ts";
import { checkNamedObjects, checkPrefix, checkXref } from "./checks.ts";
import { inflate } from "./inflate.ts";
import { fileKind } from "./kind.ts";
import type { ObjectChange, ObjectDoc } from "./layer.ts";
import { openObjects, openPdfFile } from "./open.ts";
import { appendByHand, buildHybrid, buildLinearized, buildPdf, formObjects, lastStartxref } from "./testing/build.ts";
import { keyOf, pdfArray, pdfDict, pdfLatin1, pdfName, pdfNum, pdfRef, pdfStream, withKey, type PdfValue } from "./value.ts";

const ref = (text: string): ObjRef => text as ObjRef;
const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));
const text = (bytes: Uint8Array): string => new TextDecoder("latin1").decode(bytes);
const form = (): Uint8Array => buildPdf(formObjects("Ada"), "/Root 1 0 R");
const LIMITS = { bytes: 150_000_000, pages: 3_000, objects: 2_000_000, openMs: 20_000 };

/** The files by how they list their objects, with how many revisions and objects each has. */
const LISTED: Readonly<Record<string, readonly [Uint8Array, revisions: number, objects: number]>> = {
  "a table": [form(), 1, 8],
  "a stream of entries": [buildPdf(formObjects("Ada"), "/Root 1 0 R", "stream"), 1, 9],
  "a table and a stream beside it": [buildHybrid(), 1, 7],
  "two tables, the first page's in front": [buildLinearized(false), 1, 4],
  "two tables, the first of which names itself": [buildLinearized(true), 1, 4],
  "a table and one for a later change": [appendByHand(form(), [{ num: 4, body: "<< /T (Name) >>" }], "/Root 1 0 R", lastStartxref(form()), 9), 2, 8],
};
test.each(Object.entries(LISTED))("a file with %s is read whole, and an update of it keeps every byte of it", async (_, [bytes, revisions, objects]) => {
  const doc = await opened(bytes);
  expect([doc.xref.repaired, doc.revisions.length, doc.refs().length]).toEqual([false, revisions, objects]);
  const next = await opened(doc.append([]).bytes);
  expect([checkPrefix(doc.bytes, next.bytes), checkXref(doc, next), next.revisions.length]).toEqual([{ ok: true }, { ok: true }, revisions + 1]);
  expect(next.xref.linearized).toBe(false);
});

test("a file whose list of objects is broken is mended, with all that is in it", async () => {
  const whole = text(form());
  const [, second = "", third = ""] = [...whole.matchAll(/(\d{10}) 00000 n/gu)].map((m) => m[1] ?? "");
  const looped = text(appendByHand(form(), [{ num: 4, body: "<< /V (x) >>" }], "/Root 1 0 R", 9_999_999_999, 9));
  const broken = [
    whole.replace(`${second} 00000 n`, `${third} 00000 n`),
    whole.replace(/startxref[\s\S]*$/u, ""),
    looped.replace("/Prev 9999999999", `/Prev ${String(lastStartxref(latin1(looped))).padStart(10, "0")}`),
  ];
  for (const file of broken) {
    const doc = await opened(latin1(file));
    expect([doc.xref.repaired, doc.get(ref("6 0"))?.t, doc.refs().length]).toEqual([true, "stream", 8]);
  }
  const data = Uint8Array.from({ length: 4000 }, (_, k) => (k * 7) % 251);
  expect(inflate(zlibSync(data).subarray(0, -4))).toEqual(data);
});

/** The field's value changed, with what else of it. */
const filled = (doc: ObjectDoc, more: (v: PdfValue) => PdfValue = (v) => v): ObjectChange => ({ ref: ref("4 0"), value: more(withKey(doc.get(ref("4 0")) ?? pdfName("none"), "V", pdfLatin1("Bea (B.) \\ n\xe9e"))), why: "fill" });
const redrawn = (target: string): ObjectChange => ({ ref: ref(target), value: pdfStream([["Type", pdfName("XObject")]], latin1("(Bea) Tj")), why: "fill" });

test("an update holds what it was given, and the version before it is still there as it was", async () => {
  const base = await opened(form());
  const odd = pdfDict([["A#B C/D", pdfName("x y#z")], ["S", pdfLatin1("(open\\ \r\n) \xe9")], ["N", pdfArray([pdfNum(0.000001), pdfNum(-12.5), pdfNum(3e21)])]]);
  const next = await opened(base.append([filled(base, (v) => withKey(v, "Odd", odd))]).bytes);
  const now = next.get(ref("4 0"));
  expect([keyOf(now, "V"), keyOf(now, "Odd"), keyOf(base.get(ref("4 0")), "V")]).toEqual([pdfLatin1("Bea (B.) \\ n\xe9e"), odd, pdfLatin1("Ada")]);
});

test("an update that changes more than it was asked to is caught, and one that sets a value's size with its drawing is not", async () => {
  const base = await opened(form());
  const sized = (da: string) => (v: PdfValue): PdfValue => withKey(v, "DA", pdfLatin1(da));
  const caught = async (...changes: readonly ObjectChange[]): Promise<boolean> => {
    const { bytes, added } = base.append(changes);
    const next = await opened(bytes);
    return !(checkNamedObjects(base, next, changes, added).ok && checkXref(base, next).ok);
  };
  expect(await caught(filled(base), redrawn("7 0"))).toBe(false);
  expect(await caught(filled(base, sized("/Helv 7.8 Tf 0 g")), redrawn("7 0"))).toBe(false);
  expect(await caught(filled(base), redrawn("6 0"))).toBe(true);
  expect(await caught(filled(base, sized("/Cour 7.8 Tf 0 g")), redrawn("7 0"))).toBe(true);
  expect(await caught(filled(base, sized("/Helv 3.9 Tf 0 g")), redrawn("7 0"))).toBe(true);
  expect(await caught({ ref: "new", value: pdfDict([["P", pdfRef(ref("77 0"))]]), why: "note" })).toBe(true);
  const sneaked = await opened(appendByHand(base.bytes, [{ num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" }], "/Root 1 0 R", lastStartxref(base.bytes), 9));
  expect(checkNamedObjects(base, sneaked, [], [])).toMatchObject({ ok: false, ref: "1 0" });
  const other = Uint8Array.from([...base.bytes, 10]);
  other[100] = (other[100] ?? 0) ^ 1;
  expect(checkPrefix(base.bytes, other).ok).toBe(false);
});

test("a file written anew holds the objects it is to keep once, and nothing of what was replaced", async () => {
  const base = await opened(appendByHand(form(), [{ num: 4, body: "<< /T (Name) /V (Bea) /FT /Tx >>" }], "/Root 1 0 R", lastStartxref(form()), 9));
  const keep = new Set(["1 0", "2 0", "3 0", "4 0", "5 0", "8 0"].map(ref));
  const written = base.rewrite(keep, [{ ref: ref("4 0"), value: withKey(base.get(ref("4 0")) ?? pdfName("none"), "V", pdfLatin1("Cy")), why: "fill" }]);
  if (!(written instanceof Uint8Array)) throw new Error("refused");
  const copy = await opened(written);
  expect([copy.revisions.length, [...copy.refs()].sort(), keyOf(copy.get(ref("4 0")), "V")]).toEqual([1, [...keep].sort(), pdfLatin1("Cy")]);
  expect(text(written)).not.toMatch(/Ada|Bea/u);
});

const engine = (answer: "open" | "deadline", calls: number[] = []): PdfEngine => ({
  open: (bytes) => {
    calls.push(bytes.length);
    return Promise.resolve(answer === "deadline" ? { refused: "deadline" as const } : ({ pageCount: 1 } as EngineDoc));
  },
});

test("a file that is no PDF, too large, without pages or locked is refused with why, before a page of it is read", async () => {
  const locked = (keys: string): Uint8Array => buildPdf(formObjects("Ada"), `/Root 1 0 R /ID [<00><00>] /Encrypt << /Filter /Standard ${keys} >>`);
  for (const [bytes, limits, why] of [
    [latin1("PK\u0003\u0004 not a pdf"), LIMITS, { reason: "not_pdf" }],
    [form(), { ...LIMITS, bytes: 100 }, { reason: "too_large" }],
    [form(), { ...LIMITS, pages: 0 }, { reason: "too_large" }],
    [form(), { ...LIMITS, objects: 3 }, { reason: "too_large" }],
    [buildPdf(formObjects("Ada"), "/Info 2 0 R"), LIMITS, { reason: "malformed" }],
    [locked("/V 5 /R 6 /P -1028"), LIMITS, { reason: "encrypted", case: "revision", permissions: -1028 }],
    [latin1("%PDF-1.4\n1 0 obj << /Type /Catalog >> endobj\ntrailer << /Root 1 0 R /Encrypt << /Filter /Standard /R 3 /P -44 >> >>\n"), LIMITS, { reason: "encrypted", case: "rc4" }],
  ] as const) {
    const calls: number[] = [];
    expect(await openPdfFile(bytes, engine("open", calls), limits)).toMatchObject({ ok: false, refusal: why });
    expect(calls).toEqual([]);
  }
  expect(await openPdfFile(form(), engine("deadline"), LIMITS)).toMatchObject({ ok: false, refusal: { reason: "engine_deadline" } });
});

test("a form that is a program, and a folder of files, are told from a document", async () => {
  const kind = async (catalog: string, of = "<< /Fields [] >>"): Promise<unknown> => {
    const o = await openObjects(buildPdf([{ num: 1, body: `<< /Type /Catalog /Pages 2 0 R ${catalog} >>` }, ...formObjects("Ada").slice(1, 4), { num: 5, body: of }, { num: 6, body: "<< /Length 0 >>\nstream\n\nendstream" }], "/Root 1 0 R"), LIMITS);
    return o.ok ? fileKind(o.doc) : o.refusal;
  };
  expect(await kind("/AcroForm 5 0 R")).toBe("document");
  expect(await kind("/AcroForm 5 0 R", "<< /Fields [4 0 R] /XFA [(datasets) 6 0 R] >>")).toBe("document");
  expect(await kind("/AcroForm 5 0 R", "<< /Fields [] /XFA [(template) 6 0 R] >>")).toBe("xfa_dynamic");
  expect(await kind("/Collection << >>")).toBe("portfolio");
});
