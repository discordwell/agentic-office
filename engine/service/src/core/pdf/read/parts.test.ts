import { createHash } from "node:crypto";
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { detachedCms, SHA256 } from "../sig/testing/cms.ts";
import { fsTypeOf } from "./fonts.ts";
import type { PdfModel } from "./model.ts";
import { readPdf } from "./read.ts";
import { fakeEngineDoc, type FakePage } from "./testing/engine.ts";
import { countingAnchors, noForm } from "./testing/index.ts";

async function modelOf(bytes: Uint8Array, pages: readonly FakePage[]): Promise<PdfModel> {
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc(pages) },
    { anchors: countingAnchors(), form: noForm },
  );
}

const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);
const PAGE: BuildObject[] = [
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  { num: 4, body: streamBody("", "") },
];

describe("notes, the outline, attachments, scripts and kept objects", () => {
  const bytes = buildPdf(
    [
      {
        num: 1,
        body: "<< /Type /Catalog /Pages 2 0 R /Outlines 20 0 R /OpenAction 30 0 R /Names << /Dests 31 0 R /EmbeddedFiles 32 0 R >> >>",
      },
      ...PAGE,
      {
        num: 3,
        body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R] /ITXT (5.0) >>",
      },
      {
        num: 10,
        body: "<< /Type /Annot /Subtype /Highlight /Rect [72 682 300 700] /QuadPoints [72 700 300 700 72 682 300 682] /T (Legal) /Contents (Check the date) /M (D:20261201120000Z) >>",
      },
      {
        num: 11,
        body: "<< /Type /Annot /Subtype /Text /Rect [10 10 30 30] /IRT 10 0 R /T (Clerk) /Contents (Checked) /F 2 >>",
      },
      { num: 20, body: "<< /Type /Outlines /First 21 0 R /Last 22 0 R /Count 2 >>" },
      {
        num: 21,
        body: "<< /Title (Notice) /Parent 20 0 R /Next 22 0 R /Dest [3 0 R /XYZ 0 700 0] >>",
      },
      {
        num: 22,
        body: "<< /Title (Map) /Parent 20 0 R /Prev 21 0 R /A << /S /URI /URI (https://example.org) >> >>",
      },
      { num: 30, body: "<< /S /JavaScript /JS (app.alert(1)) >>" },
      { num: 31, body: "<< /Names [(hearing) [3 0 R /Fit]] >>" },
      {
        num: 32,
        body: "<< /Names [(Site plan.dwg) << /Type /Filespec /F (Site plan.dwg) /EF << /F 33 0 R >> >>] >>",
      },
      {
        num: 33,
        body: streamBody(
          "/Type /EmbeddedFile /Subtype /application#2Facad /Params << /Size 12 >>",
          "DWG bytes...",
        ),
      },
    ],
    "/Root 1 0 R",
  );
  const runs = [{ text: "14 January 2027", x: 72, baseline: 96 }];

  test("a markup note quotes the page text under its quads; a reply names its parent; a hidden note is hidden", async () => {
    const m = await modelOf(bytes, [{ runs }]);
    const [highlight, reply] = m.notes;
    expect([
      highlight?.kind,
      highlight?.author,
      highlight?.text,
      highlight?.on?.quoted,
      highlight?.modified,
    ]).toEqual(["highlight", "Legal", "Check the date", "14 January 2027", "2026-12-01T12:00:00Z"]);
    expect([reply?.kind, reply?.replyTo === highlight?.anchor, reply?.hidden]).toEqual([
      "note",
      true,
      true,
    ]);
    expect(m.hidden).toContainEqual({ fact: "hidden_note", note: reply?.anchor });
  });

  test("the outline keeps titles and targets; named destinations and attachments are counted and listed", async () => {
    const m = await modelOf(bytes, [{ runs }]);
    expect(m.outline.map((o) => [o.title, o.target])).toEqual([
      ["Notice", { page: "o3", top: 92 }],
      ["Map", { url: "https://example.org" }],
    ]);
    expect(m.destinations).toBe(1);
    expect(m.attachments).toEqual([
      { name: "Site plan.dwg", bytes: 12, mime: "application/acad", where: "document" },
    ]);
  });

  test("scripts are counted and never run, and the kept objects name them and unknown page keys", async () => {
    const m = await modelOf(bytes, [{ runs }]);
    expect(m.scripts).toEqual({ document: 1, formats: 0, calculations: 0, other: 0 });
    expect(m.hidden).toContainEqual({ fact: "script", where: "open_action", count: 1 });
    expect(m.kept.map((k) => k.kind)).toEqual(["javascript", "unknown_page_key"]);
  });
});

describe("signatures as read", () => {
  test("a certification's DocMDP, its field's /Lock with the PDF 2.0 /P, and the digest", async () => {
    const head = (contents: string, range: string): BuildObject[] => [
      {
        num: 1,
        body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /SigFlags 3 >> /Perms << /DocMDP 6 0 R >> >>",
      },
      ...PAGE,
      { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>" },
      {
        num: 5,
        body: "<< /FT /Sig /T (Clerk) /V 6 0 R /Lock << /Type /SigFieldLock /Action /Include /Fields [(Total)] /P 1 >> /Rect [0 0 0 0] /Subtype /Widget >>",
      },
      {
        num: 6,
        body: `<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Tolvey County Clerk) /M (D:20261120090000-05'00') /Reference [<< /Type /SigRef /TransformMethod /DocMDP /TransformParams << /P 2 /V /1.2 >> >>] /ByteRange ${range} /Contents <${contents}> >>`,
      },
    ];
    // The range must name the file's own bytes, so the file is built twice: once to place /Contents, then signed.
    const placeholder = "0".repeat(2400);
    const first = buildPdf(
      head(placeholder, "[0 0000000000 0000000000 0000000000]"),
      "/Root 1 0 R",
    );
    const text = new TextDecoder("latin1").decode(first);
    const start = text.indexOf(`<${placeholder}>`);
    const end = start + placeholder.length + 2;
    const pad = (n: number): string => String(n).padStart(10, "0");
    const range = `[0 ${pad(start)} ${pad(end)} ${pad(first.length - end)}]`;
    const ranged = latin1(text.replace("[0 0000000000 0000000000 0000000000]", range));
    const signed = new Uint8Array([...ranged.subarray(0, start), ...ranged.subarray(end)]);
    const cms = detachedCms({
      digestOid: SHA256,
      messageDigest: new Uint8Array(createHash("sha256").update(signed).digest()),
    });
    const hex = Array.from(cms, (b) => b.toString(16).padStart(2, "0"))
      .join("")
      .padEnd(placeholder.length, "0");
    const final = latin1(new TextDecoder("latin1").decode(ranged).replace(placeholder, hex));
    const m = await modelOf(final, [{}]);
    const [s] = m.signatures;
    expect([s?.kind, s?.docMdp, s?.lock, s?.signer, s?.when, s?.digest, s?.covers.whole]).toEqual([
      "certification",
      2,
      { action: "Include", fields: ["Total"], p: 1 },
      "Tolvey County Clerk",
      "2026-11-20T09:00:00-05:00",
      "intact",
      true,
    ]);
    expect(m.rights.byFamily.fill).toEqual({ ok: false, by: s?.key, rule: "docmdp_1" });
    expect(m.revisions[0]?.signedBy).toEqual([s?.key]);
  });
});

describe("fonts", () => {
  test("fsType comes from an embedded program's OS/2 table, and a program with none reads none", () => {
    const sfnt = new Uint8Array(12 + 16 + 12);
    const view = new DataView(sfnt.buffer);
    view.setUint32(0, 0x00010000);
    view.setUint16(4, 1);
    sfnt.set(new TextEncoder().encode("OS/2"), 12);
    view.setUint32(12 + 8, 28);
    view.setUint16(28 + 8, 8);
    expect(fsTypeOf(sfnt)).toBe(8);
    expect(fsTypeOf(new TextEncoder().encode("%!PS-AdobeFont-1.0"))).toBeNull();
  });
});
