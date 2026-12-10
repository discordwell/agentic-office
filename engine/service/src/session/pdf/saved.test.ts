// A save that replaces a value on a file no signature covers writes the file whole. Where the file written whole does
// not read back the same, the save adds its revision and keeps every earlier one, so the receipt's word that an
// earlier revision keeps what was replaced holds for every value: a fold of the saves before it would drop some.
import { expect, it } from "vitest";
import type { ObjRef } from "@agentic-office/types";
import { openObjects, pdfLatin1, withKey, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { buildPdf, formObjects } from "../../core/pdf/objects/testing/build.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { savedOf } from "./apply.ts";

const NAME = "4 0" as ObjRef;
const UNSIGNED = { signatures: [] } as unknown as PdfModel;

async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const r = await openObjects(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  return r.doc;
}

/** `doc` with one update of ours that sets the field's value to `value`. */
async function filled(doc: ObjectDoc, value: string): Promise<ObjectDoc> {
  const field = doc.get(NAME);
  if (field === null) throw new Error("no field");
  const change = { ref: NAME, value: withKey(field, "V", pdfLatin1(value)), why: "fill" as const };
  return opened(doc.append([change]).bytes);
}

/** A stand-in whose file written whole reads back with the field's value one letter off. */
function misread(doc: ObjectDoc): ObjectDoc {
  const rewrite: ObjectDoc["rewrite"] = (keep, changes) => {
    const text = Buffer.from(doc.rewrite(keep, changes)).toString("latin1");
    return new Uint8Array(Buffer.from(text.replace("(Ann)", "(Anm)"), "latin1"));
  };
  return { ...doc, rewrite };
}

it("keeps every revision when the file written whole does not read back the same", async () => {
  // Two saves of ours after the file as it came in: the first's "Bo" is a value the second replaced.
  const doc = await filled(
    await filled(await opened(buildPdf(formObjects("Ada"), "/Root 1 0 R")), "Bo"),
    "Ann",
  );
  expect((await savedOf(UNSIGNED, doc, true)).how).toBe("whole");
  expect(await savedOf(UNSIGNED, misread(doc), true)).toEqual({ bytes: null, how: "appended" });
});
