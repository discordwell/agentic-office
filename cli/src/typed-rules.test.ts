// Rows of underscores typed as lines to sign on are said once by the save that types them, with the tab stop that
// draws such a line, and that form as given draws one a row across the text. A document that has its own is left to it.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROW = "_".repeat(40);
const said = (text: string): string[] => text.split("\n").filter((l) => l.includes("underscores"));

const bodyOf = (file: string): string => join(`${file}.ao`, "body.md");

/** The body with `lines` over its end line, and saved: the receipt. */
async function plus(file: string, ...lines: string[]): Promise<string> {
  const was = readFileSync(bodyOf(file), "utf8").trimEnd().split("\n");
  writeFileSync(bodyOf(file), `${[...was.slice(0, -1), ...lines, was.at(-1)].join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

async function made(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "pledge.docx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(bodyOf(file), readFileSync(bodyOf(file), "utf8").replace("\n", " Pledge\n"));
  return file;
}

describe("rows of underscores typed as lines to sign on", () => {
  it("are said once, with a form that draws a line a row", async () => {
    const file = await made();
    const lines = said(await plus(file, "Signed by", ROW, ROW, `Date: ${ROW}`));
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatch(/^body\.md lines 3 to 5 are lines typed with underscores/u);
    const form = /`(\[tabs 468 pt underlined[^`]*⇥)`/u.exec(lines[0] ?? "")?.[1] ?? "";
    const body = readFileSync(bodyOf(file), "utf8");
    writeFileSync(bodyOf(file), body.replaceAll(` ${ROW}\n`, ` ${form}\n`));
    const r = await runAo(["save", file], NO_RENDERER);
    expect(r.exit, r.text).toBe(0);
    expect(mainXml(file).match(/<w:tab [^>]*w:leader="underscore"[^>]*\/>/gu)).toHaveLength(2);
  });

  it("are no line to sign on as the prompt of a form field, which the words typed in it take the place of", async () => {
    const file = await made();
    expect(said(await plus(file, `Name: ⟦control "${ROW}"⟧`))).toEqual([]);
    expect(said(await plus(file, `Place: ⟦control "${ROW}"⟧ Signed: ${ROW}`))).toHaveLength(1);
  });

  it("are left alone in a document that has its own, and so is a short blank in a sentence", async () => {
    const file = await made();
    expect(said(await plus(file, "Paid by ____ on the day."))).toEqual([]);
    await plus(file, ROW);
    expect(said(await plus(file, "Witness", ROW))).toEqual([]);
  });
});
