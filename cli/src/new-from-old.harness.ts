// ao new --from on old files, made by the real soffice (SOFFICE or the one on the PATH): what stood in each stands in
// the new file by ao's own count, and nothing the old file links is asked of any server.
import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { gunzipSync } from "node:zlib";
import { afterAll, afterEach, beforeAll, beforeEach, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

let env: NodeJS.ProcessEnv = {};
let server: Server;
const asked: string[] = [];
beforeAll(async () => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
  server = createServer((request, answer) => {
    asked.push(request.url ?? "");
    answer.writeHead(404).end();
  });
  await new Promise<void>((ready) => server.listen(0, "127.0.0.1", ready));
});
afterAll(() => {
  server.close();
});
beforeEach(() => {
  asked.length = 0;
});
afterEach(removeCopies);

const old = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`./testing/from-old/${name}`, import.meta.url))));

it.each(["winch.doc", "winch.odt", "winch.rtf"])("makes a Word file of %s that holds all of it", async (name) => {
  const source = written(name, old(name));
  const made = join(dirname(source), "made.docx");
  const said = await runAo(["new", made, "--from", source], env);
  expect(said.text).toContain(
    "Counted in both files and the same: 82 words, 2 tables, 1 picture, 1 footnote, 1 endnote, 1 comment, 2 words inserted and 4 words deleted as tracked changes.",
  );
  expect(said.exit).toBe(0);
  expect(mainXml(made)).toContain("until the last boat is up");
});

it.each(["tides.xls", "tides.ods"])("makes a workbook of %s that holds all of it", async (name) => {
  const source = written(name, old(name));
  const said = await runAo(["new", join(dirname(source), "made.xlsx"), "--from", source], env);
  expect(said.text).toContain(
    "Counted in both files and the same: 3 sheets, 39 cells, 9 formulas with what they show, 1 note, 1 picture, 1 chart, 3 words in text boxes and shapes, 1 name.",
  );
  // One formula is today's date, which LibreOffice works out anew: no fault.
  expect(said.exit).toBe(0);
});

it.each(["mooring.ppt", "mooring.odp"])("makes a deck of %s that holds all of it", async (name) => {
  const bytes = name.endsWith(".ppt") ? new Uint8Array(gunzipSync(old(`${name}.gz`))) : old(name);
  const source = written(name, bytes);
  const said = await runAo(["new", join(dirname(source), "made.pptx"), "--from", source], env);
  expect(said.text).toContain(
    "Counted in both files and the same: 3 slides (1 hidden), 28 words on them, 9 words of notes, 1 table, 1 picture, 1 comment.",
  );
  expect(said.exit).toBe(0);
});

it("asks no server for what a file links", async () => {
  const at = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  const page = `<html><head><link rel="stylesheet" href="${at}/look.css"></head><body><p>Coil the tail</p><img src="${at}/panel.png"></body></html>`;
  const source = written("page.doc", new TextEncoder().encode(page));
  const made = join(dirname(source), "page.docx");
  const said = await runAo(["new", made, "--from", source], env);
  expect(said.exit).toBe(0);
  expect(mainXml(made)).toContain("Coil the tail");
  expect(said.text).toContain("Not counted: ao does not read page.doc itself (it is a web page or plain text under that name)");
  expect(asked).toEqual([]);
});
