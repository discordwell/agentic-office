// The gate and the guard's limits: an encrypted file's /P is one more row of the one rights gate; a fill
// may not change an indirect string or number, while a note may change an indirect /Annots array; and a /DR font
// draws only what its encoding holds, at the standard 14 widths.
import { describe, expect, test } from "vitest";
import type { SignatureModel } from "@agentic-office/contracts";
import { permitsOf } from "@agentic-office/contracts";
import type { ObjRef, SigKey } from "@agentic-office/types";
import { checkNamedObjects } from "../objects/checks.ts";
import type { ObjectChange, ObjectDoc } from "../objects/layer.ts";
import { openObjects } from "../objects/open.ts";
import { buildPdf, formObjects } from "../objects/testing/build.ts";
import { pdfArray, pdfLatin1, pdfRef } from "../objects/value.ts";
import { rightsOf } from "../sig/rights.ts";
import { drawFont } from "./fonts.ts";

const ref = (t: string): ObjRef => t as ObjRef;
async function open(bytes: Uint8Array): Promise<ObjectDoc> {
  const o = await openObjects(bytes);
  if (!o.ok) throw new Error(JSON.stringify(o.refusal));
  return o.doc;
}
const FILL_FORMS = 1 << 8;
const ANNOTATE = 1 << 5;

describe("the rights gate reads an encrypted file's /P", () => {
  const cert: SignatureModel = {
    key: "12" as SigKey,
    kind: "certification",
    field: "Sig",
    signer: "Clerk",
    when: null,
    reason: null,
    subFilter: "adbe.pkcs7.detached",
    byteRange: [0, 1, 2, 3],
    covers: { revision: 1, of: 1, whole: true },
    digest: "intact",
    docMdp: 2,
    lock: null,
    usage: null,
  };
  test("a /P without the fill-forms and annotate bits forbids filling, named by its encryption dictionary", () => {
    const r = rightsOf({
      signatures: [],
      form: null,
      permissions: { by: "40" as SigKey, permits: permitsOf(0) },
    });
    expect(r.byFamily.fill).toEqual({ ok: false, by: "40", rule: "permissions" });
  });
  test("the annotate bit alone lets a form be filled (ISO 32000-1 table 22)", () => {
    const r = rightsOf({
      signatures: [],
      form: null,
      permissions: { by: "40" as SigKey, permits: permitsOf(ANNOTATE) },
    });
    expect(r.byFamily.fill.ok).toBe(true);
    expect(r.byFamily.annotate.ok).toBe(true);
  });
  test("the fill-forms bit allows filling and not notes", () => {
    const r = rightsOf({
      signatures: [],
      form: null,
      permissions: { by: "40" as SigKey, permits: permitsOf(FILL_FORMS) },
    });
    expect([r.byFamily.fill.ok, r.byFamily.annotate.ok]).toEqual([true, false]);
  });
  test("the file's own /P is heard before a certification that also forbids", () => {
    const r = rightsOf({
      signatures: [cert],
      form: null,
      permissions: { by: "40" as SigKey, permits: permitsOf(FILL_FORMS) },
    });
    expect(r.byFamily.annotate).toEqual({ ok: false, by: "40", rule: "permissions" });
  });
});

describe("named_objects puts each family's limit on indirect values", () => {
  const objects = formObjects("Ada").map((o) => {
    if (o.num === 3) return { ...o, body: o.body.replace("/Annots [4 0 R]", "/Annots 10 0 R") };
    if (o.num === 4) return { ...o, body: o.body.replace("/V (Ada)", "/V 9 0 R") };
    return o;
  });
  const bytes = buildPdf(
    [...objects, { num: 9, body: "(Ada)" }, { num: 10, body: "[4 0 R]" }],
    "/Root 1 0 R",
  );
  async function judged(changes: readonly ObjectChange[]) {
    const base = await open(bytes);
    const { bytes: next, added } = base.append(changes);
    return checkNamedObjects(base, await open(next), changes, added);
  }
  test("a fill that rewrites an indirect string is refused", async () => {
    expect(await judged([{ ref: ref("9 0"), value: pdfLatin1("Bea"), why: "fill" }])).toMatchObject(
      {
        ok: false,
        check: "named_objects",
        ref: "9 0",
      },
    );
  });
  test("a note that rewrites an indirect /Annots array passes", async () => {
    const annots = pdfArray([pdfRef(ref("4 0")), pdfRef(ref("4 0"))]);
    expect(await judged([{ ref: ref("10 0"), value: annots, why: "note" }])).toEqual({ ok: true });
  });
});

describe("a /DR font", () => {
  test("draws what its encoding holds, at the standard 14 widths, and names what it lacks", async () => {
    const doc = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const font = drawFont(doc, "Helv");
    expect(font?.encode("Ada").missing).toEqual([]);
    expect(font?.encode("Nguyễn").missing).toEqual(["ễ"]);
    expect(font?.width("A".charCodeAt(0))).toBe(667);
    expect(drawFont(doc, "Nope")).toBeNull();
  });

  test("of two bytes a letter reads its widths, however large the numbers of its runs", async () => {
    const font = formObjects("Ada").map((o) => ({ ...o, body: o.body.replace(/\/Helv \d+ 0 R/u, "/Helv 20 0 R") }));
    const composite = [
      { num: 20, body: "<< /Type /Font /Sub#74ype /Type0 /BaseFont /Punt /Encoding /Identity-H /DescendantFonts [21 0 R] >>" },
      { num: 21, body: "<< /Type /Font /Sub#74ype /CIDFontType2 /BaseFont /Punt /DW 500 /W [3 5 640 9007199254740992 9007199254740992 700] >>" },
    ];
    const read = drawFont(await open(buildPdf([...font, ...composite], "/Root 1 0 R")), "Helv");
    expect([4, 6].map((code) => read?.width(code))).toEqual([640, 500]);
  });
});
