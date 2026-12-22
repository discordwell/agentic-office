// A column is as wide as the words it holds, and a Chinese, Japanese or Korean letter is about two digits wide: a new
// table in a document keeps short words of them on one line, and a workbook names the texts its columns cut off and
// gives wrapped ones the height they take.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newFile } from "./testing/new-file.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A cell's sides, in twentieths of a point. */
const SIDES = 2 * 108;

describe("a new table in a document", () => {
  it.each([
    ["Chinese", ["船名", "停靠时间", "负责人和注意事项"], ["白鹭", "四月至九月", "林师傅负责，进港前请先用对讲机联系值班室，日落前必须归还码头"]],
    ["Japanese", ["船名", "長さ", "担当者と注意"], ["コンテナ船", "十二メートル", "入港の前に無線で当番室へ連絡し、日没までに桟橋へ戻してください"]],
    ["Korean", ["배 이름", "길이", "주의할 점"], ["작은어선호", "육미터", "입항 전에 무전으로 당번실에 알려 주시고 해 지기 전에 돌려주십시오"]],
  ])("keeps short words of %s on one line", async (_, head, row) => {
    const file = await newFile("Quay.docx", ["桟橋", "", `| ${head.join(" | ")} |`, `| ${row.join(" | ")} |`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const widths = [...mainXml(file).matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]));
    for (const k of [0, 1]) {
      const letters = Math.max(...[head, row].flatMap((r) => (r[k] ?? "").split(" ").map((w) => w.length)));
      expect((widths[k] ?? 0) - SIDES).toBeGreaterThanOrEqual(letters * 11 * 20);
    }
  });
});

describe("a workbook's columns", () => {
  const book = async (cells: readonly string[], looks: readonly string[] = []): Promise<string> => {
    const file = written("Quay.xlsx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    const add = (name: string, lines: readonly string[]): void => {
      const path = join(`${file}.ao`, name);
      writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.map((l) => `${l}\n`).join("")}`);
    };
    add("sheets/Sheet1.md", cells);
    if (looks.length > 0) add("format.md", looks);
    return (await runAo(["save", file], {})).text;
  };

  it("are told to be too narrow for Chinese words by the letters' own width", async () => {
    // Six letters are twelve digits wide, a column 9.14; four are eight.
    const saved = await book(["A1: 四月至九月底", "B1: 船", "A2: 四月九月", "B2: 船"]);
    expect(saved).toMatch(/column A: A1, which this save wrote, shows its text cut off by the next cell; width 1[2-5] shows it whole/u);
  });

  it("give wrapped Chinese words a row as tall as their lines", async () => {
    // 40 letters, four to a line: ten lines of 15 points at least.
    const saved = await book([`A1: ${"码头办公室早上开门".repeat(5).slice(0, 40)}`], ["A1: wrap"]);
    const tall = Number(/row 1 made ([\d.]+) pt tall/u.exec(saved)?.[1]);
    expect(tall).toBeGreaterThanOrEqual(150);
  });
});
