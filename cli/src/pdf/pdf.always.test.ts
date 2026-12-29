// One round of the commands with a PDF: opened, its form, a note and a printed line changed in its folder, saved, taken
// back and closed.
import { existsSync } from "node:fs";
import { noted, texts, values } from "@agentic-office/calls/pdf/testing/calls";
import { afterEach, expect, test } from "vitest";
import { removeFolders } from "../testing/page-files.ts";
import { ao, bytesOf, edit, folder, LEASE, put } from "./testing/run.ts";

afterEach(removeFolders);

test("open lays a file out, save writes what was typed in its folder in one go, undo takes it back, and close takes the folder away", async () => {
  const file = put({ "Lease.pdf": LEASE });
  const open = await ao("open", file);
  expect([open.exit, open.text]).toEqual([0, expect.stringContaining("Lease.pdf: 2 pages, a form of 1 field")]);
  edit(file, "fields.md", (t) => t.replace("Heron", "Curlew"));
  edit(file, "notes.md", (t) => `${t}on page 1 "deposit": Three?\n`);
  edit(file, "pages/02.md", (t) => t.replace("nine", "ten"));
  expect([(await ao("close", file)).exit, existsSync(`${file}.ao`)]).toEqual([1, true]);
  const save = await ao("save", file);
  expect([save.exit, await values(bytesOf(file)), await noted(bytesOf(file)), (await texts(bytesOf(file))).at(-1)]).toEqual([0, ["Curlew"], ["Three?"], "Boats leave at ten."]);
  expect(save.text.split("\n").filter((l) => /fields\.md|notes\.md|pages\/02\.md/u.test(l)).length).toBeGreaterThanOrEqual(3);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  expect([(await ao("undo", file)).exit, Buffer.from(bytesOf(file)).equals(LEASE), folder(file, "fields.md")]).toEqual([0, true, expect.stringContaining(": Heron")]);
  expect([(await ao("close", file)).exit, existsSync(`${file}.ao`)]).toEqual([0, false]);
});
