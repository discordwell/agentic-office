// TEXT with a code of zeros, "00" padding a number to two digits, is the commonest TEXT there is: a save stores its
// text as Excel shows it, so a viewer that does not work the file out shows it too. Excel pads with zeros, rounds a
// half away from zero and keeps the minus unless the value rounds to zero. A code ao does not work out stays without
// a value, and the receipt names codes it does.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Each value in column A, each code across, and the text Excel shows for TEXT(value, code). */
const CODES = ["00", "000", "00.0", "0000", "00%"];
const ROWS: readonly (readonly [number, readonly string[]])[] = [
  [7, ["07", "007", "07.0", "0007", "700%"]],
  [-7, ["-07", "-007", "-07.0", "-0007", "-700%"]],
  [123, ["123", "123", "123.0", "0123", "12300%"]],
  [2.5, ["03", "003", "02.5", "0003", "250%"]],
  [0, ["00", "000", "00.0", "0000", "00%"]],
  [-0.4, ["00", "000", "-00.4", "0000", "-40%"]],
  [7.25, ["07", "007", "07.3", "0007", "725%"]],
  [0.075, ["00", "000", "00.1", "0000", "08%"]],
];

/** The book saved after these lines were written under its one sheet's lines; the receipt and the stored values. */
async function saved(lines: readonly string[]): Promise<{ text: string; value: (a: string) => string }> {
  const s = new XSheet("Hutches");
  ROWS.forEach(([v], i) => s.put(i + 1, 1, { v }));
  const file = bookFile("Hutches.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Hutches.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  return {
    text: r.text,
    value: (a) => {
      const c = sheet?.cells.get(Number(a.slice(1)), a.charCodeAt(0) - 64)?.cached;
      return c?.kind === "text" ? c.s : "(none)";
    },
  };
}

describe("TEXT with a code of zeros", () => {
  it("stores the text Excel shows, padded, rounded and signed as Excel does", async () => {
    const last = ROWS.length;
    const { value } = await saved(
      CODES.map((code, j) => {
        const col = String.fromCharCode(66 + j);
        return `${col}1:${col}${last}: =TEXT(A1,"${code}")`;
      }),
    );
    const got = ROWS.flatMap(([v], i) =>
      CODES.map((code, j) => `${v} ${code} → ${value(`${String.fromCharCode(66 + j)}${i + 1}`)}`),
    );
    const want = ROWS.flatMap(([v, texts]) => CODES.map((code, j) => `${v} ${code} → ${texts[j] ?? ""}`));
    expect(got).toEqual(want);
  });

  it("stores the text joined to words around it", async () => {
    const { value } = await saved(['G1: ="Hutch "&TEXT(A1,"00")']);
    expect(value("G1")).toBe("Hutch 07");
  });

  it("leaves a code it does not work out without a value, and names codes it does", async () => {
    const { text, value } = await saved(['G1: =TEXT(A1,"0.0#")']);
    expect(value("G1")).toBe("(none)");
    expect(text).toContain('write a code of zeros, as "00", "0.00" or "0%"');
  });
});
