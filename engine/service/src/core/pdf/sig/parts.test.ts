import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { terminalFields } from "../read/index.ts";
import { rightsOf } from "./rights.ts";
import { readSignatures } from "./signatures.ts";

describe("a FieldMDP lock's PDF 2.0 /P", () => {
  test("a transform without /P takes the /P of its field's /Lock, which refuses a fill", async () => {
    const bytes = buildPdf(
      [
        {
          num: 1,
          body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 7 0 R] /SigFlags 3 >> >>",
        },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
        { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>" },
        { num: 4, body: streamBody("", "") },
        {
          num: 5,
          body: "<< /FT /Sig /T (Clerk) /V 6 0 R /Lock << /Type /SigFieldLock /Action /Include /Fields [(Total)] /P 1 >> /Rect [0 0 0 0] /Subtype /Widget >>",
        },
        {
          num: 6,
          body: "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference [<< /Type /SigRef /TransformMethod /FieldMDP /TransformParams << /Type /TransformParams /Action /Include /Fields [(Total)] /V /1.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>",
        },
        { num: 7, body: "<< /FT /Tx /T (Name) /Rect [50 700 250 720] /Subtype /Widget >>" },
      ],
      "/Root 1 0 R",
    );
    const opened = await openObjects(bytes);
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const signatures = readSignatures(opened.doc, terminalFields(opened.doc));
    const [s] = signatures;
    expect([s?.kind, s?.lock]).toEqual([
      "approval",
      { action: "Include", fields: ["Total"], p: 1 },
    ]);
    expect(rightsOf({ signatures, form: null, permissions: null }).byFamily.fill).toEqual({
      ok: false,
      by: s?.key,
      rule: "docmdp_1",
    });
  });
});
