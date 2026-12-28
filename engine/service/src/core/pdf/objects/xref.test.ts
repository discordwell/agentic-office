import { describe, expect, test } from "vitest";
import {
  appendByHand,
  buildHybrid,
  buildLinearized,
  buildPdf,
  formObjects,
  lastStartxref,
} from "./testing/build.ts";
import { zlibSync } from "fflate";
import { inflate } from "./inflate.ts";
import { readXref } from "./xref.ts";

const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));

describe("the cross-reference reader", () => {
  test("a table file is one revision ending after its %%EOF line, every object in use", () => {
    const bytes = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const chain = readXref(bytes);
    expect({
      repaired: chain.repaired,
      last: chain.sections[0]?.form,
      live: [...chain.live.keys()].sort((a, b) => a - b),
      revisions: chain.revisions.map((r) => [r.start, r.end]),
    }).toEqual({
      repaired: false,
      last: "table",
      live: [1, 2, 3, 4, 5, 6, 7, 8],
      revisions: [[0, bytes.length]],
    });
  });

  test("a cross-reference stream's PNG-predicted entries are read", () => {
    const bytes = buildPdf(formObjects("Ada"), "/Root 1 0 R", "stream");
    const chain = readXref(bytes);
    expect({
      repaired: chain.repaired,
      last: chain.sections[0]?.form,
      size: chain.size,
      live: chain.live.size,
    }).toEqual({
      repaired: false,
      last: "stream",
      size: 10,
      live: 9,
    });
  });

  test("a hybrid table takes the objects it lists as free from its /XRefStm", () => {
    const chain = readXref(buildHybrid());
    expect({
      repaired: chain.repaired,
      last: chain.sections[0]?.form,
      four: chain.live.get(4)?.entry,
      five: chain.live.get(5)?.entry,
      revisions: chain.revisions.length,
    }).toEqual({
      repaired: false,
      last: "hybrid",
      four: { kind: "c", stream: 6, index: 0 },
      five: { kind: "c", stream: 6, index: 1 },
      revisions: 1,
    });
  });

  test("an update found by /Prev is the second revision, and the objects it writes again are current there", () => {
    const base = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const next = appendByHand(
      base,
      [{ num: 4, body: "<< /T (Name) /V (Bea) >>" }],
      "/Root 1 0 R",
      lastStartxref(base),
      9,
    );
    const chain = readXref(next);
    expect({
      revisions: chain.revisions.map((r) => [r.start, r.end, r.sections.length]),
      four: chain.sectionRevision[chain.live.get(4)?.section ?? -1],
      three: chain.sectionRevision[chain.live.get(3)?.section ?? -1],
    }).toEqual({
      revisions: [
        [0, base.length, 1],
        [base.length, next.length, 1],
      ],
      four: 1,
      three: 0,
    });
  });

  test.each([false, true])(
    "a linearized original is one revision of two sections (first-page startxref names itself: %s)",
    (namesSelf) => {
      const bytes = buildLinearized(namesSelf);
      const chain = readXref(bytes);
      expect({
        repaired: chain.repaired,
        linearized: chain.linearized,
        revisions: chain.revisions.map((r) => [r.start, r.end, r.sections.length]),
      }).toEqual({ repaired: false, linearized: true, revisions: [[0, bytes.length, 2]] });
    },
  );

  test("an update to a linearized original ends its linearization and adds one revision", () => {
    const base = buildLinearized(false);
    const next = appendByHand(
      base,
      [{ num: 4, body: "<< /Type /Page /Parent 3 0 R /Rotate 90 >>" }],
      "/Root 2 0 R",
      lastStartxref(base),
      5,
    );
    const chain = readXref(next);
    expect({
      linearized: chain.linearized,
      revisions: chain.revisions.length,
      repaired: chain.repaired,
    }).toEqual({
      linearized: false,
      revisions: 2,
      repaired: false,
    });
  });

  test("a /Prev that loops back to a section already read is a repair", () => {
    const base = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const next = appendByHand(
      base,
      [{ num: 4, body: "<< /V (x) >>" }],
      "/Root 1 0 R",
      9_999_999_999,
      9,
    );
    const self = String(lastStartxref(next)).padStart(10, "0");
    const text = new TextDecoder("latin1")
      .decode(next)
      .replace("/Prev 9999999999", `/Prev ${self}`);
    const chain = readXref(latin1(text));
    expect(chain.repaired).toBe(true);
    expect(chain.problems.join(" ")).toMatch(/loops back/u);
  });

  test("an entry that points at another object's bytes is a repair", () => {
    const bytes = buildPdf(formObjects("Ada"), "/Root 1 0 R");
    const text = new TextDecoder("latin1").decode(bytes);
    const entries = [...text.matchAll(/(\d{10}) 00000 n/gu)];
    const second = entries[1]?.[1] ?? "";
    const third = entries[2]?.[1] ?? "";
    const broken = text.replace(`${second} 00000 n`, `${third} 00000 n`);
    const chain = readXref(latin1(broken));
    expect(chain.repaired).toBe(true);
    expect(chain.problems[0]).toMatch(/does not hold "2 0 obj"/u);
  });

  test("a file of 250,000 objects is read whole, as a long printed workbook converts to one", () => {
    const objects = Array.from({ length: 250_000 }, (_, k) => ({ num: k + 1, body: "null" }));
    const chain = readXref(buildPdf(objects, "/Root 1 0 R"));
    expect({ repaired: chain.repaired, live: chain.live.size, size: chain.size }).toEqual({
      repaired: false,
      live: 250_000,
      size: 250_001,
    });
  });

  test("a file with no startxref is a repair with no sections", () => {
    const chain = readXref(latin1("%PDF-1.7\n1 0 obj << >> endobj\n"));
    expect({ repaired: chain.repaired, sections: chain.sections.length }).toEqual({
      repaired: true,
      sections: 0,
    });
  });
});

test("a cross-reference stream whose data lacks its last bytes is read", () => {
  const data = Uint8Array.from({ length: 4000 }, (_, k) => (k * 7) % 251);
  expect(inflate(zlibSync(data).subarray(0, -4))).toEqual(data);
});
