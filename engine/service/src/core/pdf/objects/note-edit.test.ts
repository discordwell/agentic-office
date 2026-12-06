// A change to a printed note's text lays its box out again, and the text's size with it: the guard takes a note edit's
// new /DA beside /Contents, /M, /Rect and /AP, since the /DA holds the new size.
import { describe, expect, it } from "vitest";
import type { ObjRef } from "@agentic-office/types";
import { checkNamedObjects } from "./checks.ts";
import { openObjects } from "./open.ts";
import { buildPdf, streamBody } from "./testing/build.ts";
import { pdfLatin1, withKey } from "./value.ts";

const NOTE = "5 0" as ObjRef;

async function opened(bytes: Uint8Array) {
  const r = await openObjects(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  return r.doc;
}

describe("a change to a printed note's text", () => {
  it("may write the note's new text size in its /DA", async () => {
    const base = await opened(
      buildPdf(
        [
          { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
          { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
          {
            num: 3,
            body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [5 0 R] >>",
          },
          { num: 4, body: streamBody("", "") },
          {
            num: 5,
            body: "<< /Type /Annot /Subtype /FreeText /Rect [72 700 172 714] /Contents (Short) /DA (/Helv 9 Tf 0 g) /NM (ao-2026-12-05T00:00:00.000Z-op1) /AP << /N 6 0 R >> >>",
          },
          { num: 6, body: streamBody("/Type /XObject /Subtype /Form /BBox [0 0 100 14]", "") },
        ],
        "/Root 1 0 R",
      ),
    );
    const note = base.get(NOTE);
    if (note === null) throw new Error("no note");
    const edited = withKey(
      withKey(note, "Contents", pdfLatin1("A longer text, set smaller to fit its place")),
      "DA",
      pdfLatin1("/Helv 7 Tf 0 g"),
    );
    const changes = [{ ref: NOTE, value: edited, why: "edit_note" as const }];
    const { bytes, added } = base.append(changes);
    const verdict = checkNamedObjects(base, await opened(bytes), changes, added);
    expect(verdict.ok ? null : verdict.detail).toBeNull();
  });
});
