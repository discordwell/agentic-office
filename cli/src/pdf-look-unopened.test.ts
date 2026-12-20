// ao look on a PDF that is not open draws its pages and leaves no folder beside it; on an open one the folder stays.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const PAGE = letterPage(["0 g BT /F1 11 Tf 72 700 Td (The ferry runs every hour from the slipway.) Tj ET"]);

it("draws a file that is not open and leaves no folder of state beside it", async () => {
  const file = written("Slipway.pdf", PAGE);
  const r = await runAo(["look", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(existsSync(join(`${file}.pages`, "page-01.png"))).toBe(true);
  expect(existsSync(`${file}.ao`)).toBe(false);
});

it("keeps the folder of a file that is open", async () => {
  const file = written("Slipway.pdf", PAGE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect((await runAo(["look", file], {})).exit).toBe(0);
  expect(existsSync(join(`${file}.ao`, "notes.md"))).toBe(true);
});
