// The form of the guide a command asks for: --guide on ao open and ao new, else AO_GUIDE in the environment, which
// ao mcp's open and new read too. Each takes short or full; any other word is refused with those two, and nothing is
// made or laid out.
import { existsSync, rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const kiln = (): string =>
  wordFile("Kiln.docx", "<w:p><w:r><w:t>The kiln cools overnight.</w:t></w:r></w:p>");
/** A path in a folder of its own where no file is. */
function free(name: string): string {
  const file = written(name, new Uint8Array());
  rmSync(file);
  return file;
}

describe("a word that is no form of the guide", () => {
  it("is refused on ao open and ao new with the two it takes, and nothing is laid out or made", async () => {
    const file = kiln();
    const opened = await runAo(["open", file, "--guide", "brief"], {});
    expect(opened.exit).toBe(2);
    expect(opened.text).toMatch(/--guide takes short or full, not "brief"/u);
    expect(existsSync(`${file}.ao`)).toBe(false);
    const made = free("Glaze.xlsx");
    const refused = await runAo(["new", made, "--guide", "brief"], {});
    expect(refused.exit).toBe(2);
    expect(refused.text).toMatch(/--guide takes short or full, not "brief"/u);
    expect(existsSync(made)).toBe(false);
  });

  it("is refused in AO_GUIDE, by ao mcp's open and new too", async () => {
    const env = { AO_GUIDE: "Full" };
    const file = kiln();
    const opened = await runAo(["open", file], env);
    expect(opened.exit).toBe(2);
    expect(opened.text).toMatch(/AO_GUIDE takes short or full, not "Full"/u);
    const s = aoServer(env);
    servers.push(s);
    const made = free("Glaze.docx");
    for (const [verb, path] of [
      ["open", file],
      ["new", made],
    ] as const) {
      const answer = await s.service.call(verb, { path });
      expect(answer.isError).toBe(true);
      expect(answer.text).toMatch(/AO_GUIDE takes short or full, not "Full"/u);
    }
    expect(existsSync(`${file}.ao`)).toBe(false);
    expect(existsSync(made)).toBe(false);
  });
});

it("a good word in --guide stands before a wrong one in AO_GUIDE, and an empty AO_GUIDE asks for nothing", async () => {
  const file = kiln();
  expect((await runAo(["open", file, "--guide", "short"], { AO_GUIDE: "brief" })).exit).toBe(0);
  expect((await runAo(["open", kiln()], { AO_GUIDE: "" })).exit).toBe(0);
});

it("only an open and a new take --guide, and AO_GUIDE stops no other verb", async () => {
  const file = kiln();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const usage = await runAo(["save", file, "--guide", "short"], {});
  expect(usage.exit).toBe(2);
  expect(usage.text).toMatch(/^usage: ao open/u);
  expect((await runAo(["save", file], { AO_GUIDE: "brief" })).exit).toBe(0);
  expect((await runAo(["close", file], { AO_GUIDE: "brief" })).exit).toBe(0);
});
