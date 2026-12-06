import { describe, expect, test } from "vitest";
import type { ObjRef } from "@agentic-office/types";
import { checkNamedObjects, checkPrefix, checkXref } from "./checks.ts";
import { newRef } from "./doc.ts";
import type { ObjectChange, ObjectDoc } from "./layer.ts";
import { openObjects } from "./open.ts";
import {
  appendByHand,
  buildHybrid,
  buildLinearized,
  buildPdf,
  formObjects,
  lastStartxref,
} from "./testing/build.ts";
import {
  keyOf,
  pdfDict,
  pdfLatin1,
  pdfName,
  pdfRef,
  pdfStream,
  withKey,
  type PdfValue,
} from "./value.ts";

const ref = (text: string): ObjRef => text as ObjRef;

async function open(bytes: Uint8Array): Promise<ObjectDoc> {
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return opened.doc;
}

/** Rules 1, 2 and 6 on an update, with the file it gives. */
async function judged(base: ObjectDoc, changes: readonly ObjectChange[]) {
  const { bytes, added } = base.append(changes);
  const next = await open(bytes);
  const verdicts = [
    checkPrefix(base.bytes, bytes),
    checkNamedObjects(base, next, changes, added),
    checkXref(base, next),
  ];
  return {
    next,
    added,
    failed: verdicts.flatMap((v) => (v.ok ? [] : [`${v.check}: ${v.detail}`])),
  };
}

const fillOf = (doc: ObjectDoc, value: string): ObjectChange => {
  const field = doc.get(ref("4 0"));
  if (field === null) throw new Error("no field");
  return { ref: ref("4 0"), value: withKey(field, "V", pdfLatin1(value)), why: "fill" };
};

const files: readonly (readonly [string, () => Uint8Array, "table" | "stream"])[] = [
  ["a table file", () => buildPdf(formObjects("Ada"), "/Root 1 0 R"), "table"],
  ["a stream file", () => buildPdf(formObjects("Ada"), "/Root 1 0 R", "stream"), "stream"],
  ["a hybrid file", buildHybrid, "table"],
  ["a linearized file", () => buildLinearized(false), "table"],
];

describe("an appended update", () => {
  test.each(files)(
    "of no change on %s keeps the prefix, adds one revision and passes rules 2 and 6",
    async (_, make, form) => {
      const base = await open(make());
      const { next, failed } = await judged(base, []);
      expect({
        failed,
        revisions: next.revisions.length - base.revisions.length,
        form: next.xref.last,
      }).toEqual({
        failed: [],
        revisions: 1,
        form,
      });
    },
  );

  test("of a fill writes the value, and both versions read as they were written", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const { next, failed } = await judged(base, [fillOf(base, "Bea (B.) \\ née")]);
    const value = keyOf(next.get(ref("4 0")), "V");
    expect({
      failed,
      value: value?.t === "str" ? new TextDecoder("latin1").decode(value.v) : null,
      old: keyOf(base.get(ref("4 0")), "V"),
    }).toEqual({
      failed: [],
      value: "Bea (B.) \\ née",
      old: pdfLatin1("Ada"),
    });
  });

  test("of a fill with a new appearance named by the widget's /AP passes rule 2", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const appearance = pdfStream(
      [
        ["Type", pdfName("XObject")],
        ["Subtype", pdfName("Form")],
      ],
      new TextEncoder().encode("/Tx BMC (Bea) Tj EMC"),
    );
    const field = fillOf(base, "Bea").value;
    const widget = withKey(field, "AP", pdfDict([["N", pdfRef(newRef(base, 0))]]));
    const { failed, added } = await judged(base, [
      { ref: "new", value: appearance, why: "fill" },
      { ref: ref("4 0"), value: widget, why: "fill" },
    ]);
    expect({ failed, added }).toEqual({ failed: [], added: [newRef(base, 0)] });
  });

  test("that redraws the old appearance stream in place passes, and one that changes page content fails", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const redraw = (target: string): ObjectChange => ({
      ref: ref(target),
      value: pdfStream([["Type", pdfName("XObject")]], new TextEncoder().encode("(Bea) Tj")),
      why: "fill",
    });
    const kept = await judged(base, [fillOf(base, "Bea"), redraw("7 0")]);
    const content = await judged(base, [fillOf(base, "Bea"), redraw("6 0")]);
    expect({ kept: kept.failed, content: content.failed }).toEqual({
      kept: [],
      content: [
        "named_objects: a fill changed stream 6 0's data, which no changed widget's /AP names",
      ],
    });
  });

  test("of a fill that also changes the field's /DA fails rule 2, naming the key", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const fill = fillOf(base, "Bea");
    const { failed } = await judged(base, [
      { ...fill, value: withKey(fill.value, "DA", pdfLatin1("/Helv 9 Tf")) },
    ]);
    expect(failed).toEqual(["named_objects: a fill changed /DA of object 4 0"]);
  });

  test("of a fill that redraws a widget and lowers its /DA size alone, to no less than 4 pt, passes rule 2", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const fill = fillOf(base, "Bea");
    const redraw: ObjectChange = {
      ref: ref("7 0"),
      value: pdfStream([["Type", pdfName("XObject")]], new TextEncoder().encode("(Bea) Tj")),
      why: "fill",
    };
    const sized = async (da: string, drawn = true): Promise<string[]> =>
      (
        await judged(base, [
          { ...fill, value: withKey(fill.value, "DA", pdfLatin1(da)) },
          ...(drawn ? [redraw] : []),
        ])
      ).failed;
    const no = ["named_objects: a fill changed /DA of object 4 0"];
    expect({
      smaller: await sized("/Helv 7.8 Tf 0 g"),
      floor: await sized("/Helv 7 Tf 0 g"),
      font: await sized("/Cour 7.8 Tf 0 g"),
      colour: await sized("/Helv 7.8 Tf 1 0 0 rg"),
      larger: await sized("/Helv 12 Tf 0 g"),
      belowFloor: await sized("/Helv 5 Tf 0 g"),
      under: await sized("/Helv 3.9 Tf 0 g"),
      undrawn: await sized("/Helv 7.8 Tf 0 g", false),
    }).toEqual({
      smaller: [],
      floor: [],
      font: no,
      colour: no,
      larger: no,
      belowFloor: [],
      under: no,
      undrawn: no,
    });
  });

  test("of a fill that redraws a widget and makes its automatic /DA size a fixed one from 4 to 12 pt passes rule 2", async () => {
    const auto = formObjects("Ada").map((o) =>
      o.num === 4 ? { ...o, body: o.body.replace("/Helv 10 Tf", "/Helv 0 Tf") } : o,
    );
    const base = await open(buildPdf(auto, "/Root 1 0 R"));
    const fill = fillOf(base, "Bea");
    const redraw: ObjectChange = {
      ref: ref("7 0"),
      value: pdfStream([["Type", pdfName("XObject")]], new TextEncoder().encode("(Bea) Tj")),
      why: "fill",
    };
    const sized = async (da: string, drawn = true): Promise<string[]> =>
      (
        await judged(base, [
          { ...fill, value: withKey(fill.value, "DA", pdfLatin1(da)) },
          ...(drawn ? [redraw] : []),
        ])
      ).failed;
    const no = ["named_objects: a fill changed /DA of object 4 0"];
    expect({
      fixed: await sized("/Helv 10.4 Tf 0 g"),
      least: await sized("/Helv 4 Tf 0 g"),
      most: await sized("/Helv 12 Tf 0 g"),
      over: await sized("/Helv 12.1 Tf 0 g"),
      under: await sized("/Helv 3.9 Tf 0 g"),
      font: await sized("/Cour 10 Tf 0 g"),
      undrawn: await sized("/Helv 10.4 Tf 0 g", false),
    }).toEqual({
      fixed: [],
      least: [],
      most: [],
      over: no,
      under: no,
      font: no,
      undrawn: no,
    });
  });

  test("that writes an object no change names fails rule 2", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const sneaked = appendByHand(
      base.bytes,
      [{ num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>" }],
      "/Root 1 0 R",
      lastStartxref(base.bytes),
      9,
    );
    const next = await open(sneaked);
    expect(checkNamedObjects(base, next, [], [])).toMatchObject({ ok: false, ref: "1 0" });
  });

  test("that names an object the base does not hold is refused before a byte is built", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    expect(() => base.append([{ ref: ref("40 0"), value: pdfName("X"), why: "fill" }])).toThrow(
      /not in use in the base/u,
    );
  });

  test("whose new object names an object that does not exist fails rule 6", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const note: PdfValue = pdfDict([
      ["Type", pdfName("Annot")],
      ["P", pdfRef(ref("77 0"))],
    ]);
    const { failed } = await judged(base, [{ ref: "new", value: note, why: "note" }]);
    expect(failed).toEqual(["xref: the new revision names 77 0, which does not resolve"]);
  });

  test("that leaves an object an older one names unresolved fails rule 6", async () => {
    const base = await open(buildPdf(formObjects("Ada"), "/Root 1 0 R"));
    const regenerated = appendByHand(
      base.bytes,
      [{ num: 2, gen: 1, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" }],
      "/Root 1 0 R",
      lastStartxref(base.bytes),
      9,
    );
    expect(checkXref(base, await open(regenerated))).toMatchObject({ ok: false, ref: "2 0" });
  });

  test("of a fill on an object whose reference the base already left dangling passes rule 6", async () => {
    const objects = formObjects("Ada").map((o) =>
      o.num === 4 ? { ...o, body: o.body.replace("/P 3 0 R", "/P 3 0 R /Parent 77 0 R") } : o,
    );
    const base = await open(buildPdf(objects, "/Root 1 0 R"));
    const { failed } = await judged(base, [fillOf(base, "Bea")]);
    expect(failed).toEqual([]);
  });

  test("a rule 1 check fails when any byte of the base changed", () => {
    const base = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const next = Uint8Array.from([...base, 0x0a]);
    next[100] = (next[100] ?? 0) ^ 1;
    expect(checkPrefix(base, next)).toMatchObject({
      ok: false,
      detail: "byte 100 of the base changed",
    });
  });
});

describe("a whole new file", () => {
  test("keeps the named objects with their numbers in one revision with one table", async () => {
    const original = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const updated = appendByHand(
      original,
      [{ num: 4, body: "<< /T (Name) /V (Bea) /FT /Tx >>" }],
      "/Root 1 0 R",
      lastStartxref(original),
      9,
    );
    const base = await open(updated);
    const keep = new Set(["1 0", "2 0", "3 0", "4 0", "5 0", "8 0"].map(ref));
    const written = base.rewrite(keep, [fillOf(base, "Cy")]);
    if (!(written instanceof Uint8Array)) throw new Error("the rewrite was refused");
    const copy = await open(written);
    expect({
      revisions: copy.revisions.length,
      form: copy.xref.last,
      refs: [...copy.refs()].sort(),
      value: keyOf(copy.get(ref("4 0")), "V"),
      catalog: copy.get(ref("1 0")),
    }).toEqual({
      revisions: 1,
      form: "table",
      refs: [...keep].sort(),
      value: pdfLatin1("Cy"),
      catalog: base.get(ref("1 0")),
    });
  });
});
