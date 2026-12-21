// A look line removed whose shown word a save cannot take off alone is told to copy a cell whose whole look is the
// one its cells read as once the line is gone: the words the file's other lines still state over them, not the plain
// look. Followed, the advice gives the cells that look: the size goes, the number format stays.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const MONEY = "#,##0.00";

/** Sheet "Hods": a plain header, three loads of bricks in money, their total in a larger size. */
function hods(): Uint8Array {
  const s = new XSheet("Hods");
  s.line(1, 1, [{ v: "Load" }, { v: "Cost" }]);
  [120.5, 80.25, 64].forEach((v, k) => {
    s.line(k + 2, 1, [{ v: `load ${String(k + 1)}` }, { v, s: { numFmt: MONEY } }]);
  });
  const total = { numFmt: MONEY, font: { size: 14 } } as const;
  s.line(5, 1, [{ v: "Total" }, { f: "SUM(B2:B4)", v: 264.75, s: total }]);
  return writeXlsx({ title: "Hods", sheets: [s], names: [], date1904: false });
}

it("names a cell of the look the line leaves, and following it takes off the size alone", async () => {
  const file = written("Hods.xlsx", hods());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const was = readFileSync(format, "utf8");
  const total = /^B5: (.*)$/mu.exec(was)?.[1] ?? "";
  expect(total.split(" · ").toSorted()).toEqual([`number ${MONEY}`, "size 14"]);
  const loads = /^B2:B4: (.*)$/mu.exec(was)?.[1];
  expect(loads).toBe(`number ${MONEY}`);
  writeFileSync(format, was.replace(/^B5: .*$/mu, `B5:B6: number ${MONEY}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  const advice = /write `B5: like (\w+)`/u.exec(saved.text)?.[1] ?? null;
  expect(advice).not.toBeNull();
  const after = readFileSync(format, "utf8");
  writeFileSync(format, `${after.trimEnd()}\nB5: like ${advice ?? ""}\n`);
  const followed = await runAo(["save", file], NO_RENDERER);
  const laid = readFileSync(format, "utf8");
  // B5 reads as the loads do: in a line of the money format alone, and in no line of its own.
  const money = [...laid.matchAll(/^B(\d+)(?::B(\d+))?: (.*)$/gmu)].some(
    ([, a = "", z, words]) => Number(a) <= 5 && Number(z ?? a) >= 5 && words === `number ${MONEY}`,
  );
  expect({
    advice,
    followed: followed.exit,
    own: /^B5: /mu.test(laid),
    money,
  }).toEqual({ advice: "B2", followed: 0, own: false, money: true });
});
