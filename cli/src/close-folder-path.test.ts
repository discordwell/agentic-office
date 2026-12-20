// A document's folder, `<file>.ao`, given where a command takes the document: the command works on the document, so
// `ao close <file>.ao --discard` removes the folder, on the command line and over MCP, for a workbook, a Word file and
// a deck alike; a folder holding edits no save took is still refused.
import { existsSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const NO_RENDERER = { PATH: "" };

/** A new document named `name` in a folder of its own, laid out. */
async function made(name: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), name);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  expect(existsSync(`${file}.ao`)).toBe(true);
  return file;
}

describe("a document's folder given in place of the document", () => {
  it.each(["Tarn log.xlsx", "Tarn note.docx", "Tarn talk.pptx"])(
    "closes %s's folder on the command line",
    async (name) => {
      const file = await made(name);
      const closed = await runAo(["close", `${file}.ao/`, "--discard"], NO_RENDERER);
      expect(closed.text).toMatch(/^Closed: /u);
      expect(closed.exit).toBe(0);
      expect(existsSync(`${file}.ao`)).toBe(false);
      expect(existsSync(file)).toBe(true);
    },
  );

  it("refuses to close a folder holding edits no save took, and saves through it", async () => {
    const file = await made("Tarn log.xlsx");
    writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Gneiss\n");
    const refused = await runAo(["close", `${file}.ao`], NO_RENDERER);
    expect(refused.text).toMatch(/^Not closed: .* holds edits no save took/u);
    expect(refused.exit).toBe(1);
    const saved = await runAo(["save", `${file}.ao`, "--close"], NO_RENDERER);
    expect(saved.text).toMatch(/^Saved Tarn log\.xlsx: 1 change written/u);
    expect(existsSync(`${file}.ao`)).toBe(false);
  });

  it("closes over MCP", async () => {
    const file = await made("Tarn log.xlsx");
    const s = aoServer(NO_RENDERER);
    servers.push(s);
    const answer = await s.service.call("close", { path: `${file}.ao`, discard: true });
    expect(answer.text).toMatch(/^Closed: /u);
    expect(answer.isError).toBe(false);
    expect(existsSync(`${file}.ao`)).toBe(false);
  });
});
