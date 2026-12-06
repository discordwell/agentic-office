// The host's converter cache: a second look at unchanged bytes converts nothing, changed bytes convert again,
// and conversions run one at a time.
import { describe, expect, test } from "vitest";
import { cachedConverter } from "./cache.ts";

const PDF = new TextEncoder().encode("%PDF-1.7\n%%EOF\n");

describe("cachedConverter", () => {
  test("converts unchanged bytes once, and changed bytes again", async () => {
    const converted: Uint8Array[] = [];
    const c = cachedConverter({
      convert(input) {
        converted.push(input.bytes);
        return Promise.resolve({ ok: true, target: "pdf", pdf: PDF });
      },
    });
    const a = new Uint8Array([1, 2, 3]);
    await c.convert({ bytes: a, name: "a.docx" }, "pdf", 1000);
    await c.convert({ bytes: new Uint8Array([1, 2, 3]), name: "a.docx" }, "pdf", 1000);
    await c.convert({ bytes: new Uint8Array([1, 2, 4]), name: "a.docx" }, "pdf", 1000);
    expect(converted.map((b) => [...b])).toEqual([
      [1, 2, 3],
      [1, 2, 4],
    ]);
  });

  test("keeps no refusal, so a timed-out draft converts again", async () => {
    let calls = 0;
    const c = cachedConverter({
      convert: () => {
        calls++;
        return Promise.resolve({ ok: false, refusal: { code: "deadline", detail: "late" } });
      },
    });
    const bytes = new Uint8Array([9]);
    await c.convert({ bytes, name: "a.docx" }, "pdf", 1);
    await c.convert({ bytes, name: "a.docx" }, "pdf", 1);
    expect(calls).toBe(2);
  });

  test("runs one conversion at a time", async () => {
    let running = 0;
    let most = 0;
    const c = cachedConverter({
      async convert() {
        running++;
        most = Math.max(most, running);
        await new Promise((r) => setTimeout(r, 5));
        running--;
        return { ok: true, target: "pdf", pdf: PDF };
      },
    });
    await Promise.all(
      [1, 2, 3].map((n) => c.convert({ bytes: new Uint8Array([n]), name: "a.docx" }, "pdf", 1000)),
    );
    expect(most).toBe(1);
  });
});
