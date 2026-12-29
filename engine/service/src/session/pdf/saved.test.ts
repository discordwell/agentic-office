// What a save hands over is held to what was asked: the pages of a list as they were listed, and every earlier value
// kept where the file written whole does not read back the same.
import { expect, test } from "vitest";
import type { PdfEffect } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { pdfLatin1, withKey, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { buildPdf, formObjects } from "../../core/pdf/objects/testing/build.ts";
import { pageTree, type PdfModel } from "../../core/pdf/read/index.ts";
import { opened } from "../../core/pdf/testing/form.ts";
import { savedOf } from "./apply.ts";
import { pagesFault } from "./pages.ts";
import type { Paged } from "./types.ts";

test("a file of a page list that reads back with other pages, another order, turn or crop is refused by the page", async () => {
  const doc = await opened(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>" },
        { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] >>" },
        { num: 4, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 200] /CropBox [0 0 500 180] /Rotate 90 >>" },
      ],
      "/Root 1 0 R",
    ),
  );
  const read = { pages: pageTree(doc) } as unknown as PdfModel;
  const fault = (rotate: 0 | 90, crop: number, order: readonly string[] = ["3 0", "4 0"], count = 2): string | null =>
    pagesFault({ pages: [{ crop: [0, 0, 300, 400], rotate: 0 }, { crop: [0, 0, 500, crop], rotate }].slice(0, count) } as unknown as Paged, read, { pageOrder: order.map((o) => read.pages[o === "3 0" ? 0 : 1]?.key) } as unknown as PdfEffect);
  expect(fault(90, 180)).toBeNull();
  expect([fault(90, 180, ["3 0", "4 0"], 1), fault(90, 180, ["4 0", "3 0"]), fault(0, 180), fault(90, 200)]).toEqual([expect.stringContaining("the list has 1"), expect.stringContaining("page 1 reads back"), expect.stringContaining("page 2 turns 90"), expect.stringContaining("page 2's crop box")]);
});

test("every revision is kept when the file written whole does not read back the same", async () => {
  const at = "4 0" as ObjRef;
  const filled = (doc: ObjectDoc, value: string): Promise<ObjectDoc> => {
    const field = doc.get(at);
    if (field === null) throw new Error("no field");
    return opened(doc.append([{ ref: at, value: withKey(field, "V", pdfLatin1(value)), why: "fill" }]).bytes);
  };
  const doc = await filled(await filled(await opened(buildPdf(formObjects("Ada"), "/Root 1 0 R")), "Bo"), "Ann");
  // A stand-in whose file written whole has the value one letter off.
  const misread: ObjectDoc = { ...doc, rewrite: (keep, changes) => new Uint8Array(Buffer.from(Buffer.from(doc.rewrite(keep, changes)).toString("latin1").replace("(Ann)", "(Anm)"), "latin1")) };
  const unsigned = { signatures: [] } as unknown as PdfModel;
  expect((await savedOf(unsigned, doc, true)).how).toBe("whole");
  expect(await savedOf(unsigned, misread, true)).toEqual({ bytes: null, how: "appended" });
});
