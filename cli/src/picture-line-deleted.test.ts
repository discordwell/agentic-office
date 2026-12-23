// The line of a picture deleted from a Word file's folder: the save takes the picture out of the file with it, where it
// stayed for anybody who gets the file to take out.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { pictureWord } from "./testing/printed-pictures.ts";

afterEach(removeCopies);

/** The start of a PNG of 800 by 600 pixels, which tells its size. */
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 3, 32, 0, 0, 2, 88, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
const pier = (): string => pictureWord("Pier.docx", "The pier at dusk.", [{ name: "pier.png", bytes: PNG }], [200, 150]);
const pictures = (file: string): string[] => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  return opened.ok ? packageParts(opened.doc).flatMap((p) => (/\/media\//u.test(p.name) ? [p.name] : [])) : [];
};

it("a save that deletes a picture's line takes the picture out of the file", async () => {
  const file = pier();
  expect(pictures(file)).toHaveLength(1);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.filter((l) => !l.includes("⟦picture")));
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  expect(pictures(file)).toEqual([]);
});
