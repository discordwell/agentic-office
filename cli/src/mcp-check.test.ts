// The tool check of ao mcp: a file as it is now against a copy of the file as it was, no folder open, as ao check
// answers on the command line.
import { existsSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("names what a file lost against the file as it was, and leaves no folder", async () => {
  const body = para("The hide is open from March.") + para("Bring a torch.");
  const [old, now] = [wordFile("Hide.docx", body, para("Marsh wardens")), wordFile("Hide.docx", body)];
  const server = aoServer({ PATH: "" });
  const call = (args: Record<string, unknown>): Promise<{ text: string; isError: boolean }> => server.service.call("check", args);
  const named = await call({ path: now, against: old });
  expect(named).toEqual({ text: (await runAo(["check", now, "--against", old], { PATH: "" })).text, isError: false });
  expect(named.text).toContain('the header "Marsh wardens" is gone');
  expect((await call({ path: old, against: old })).text).toContain("nothing to mend found");
  expect((await call({ path: now, values: true })).isError).toBe(true);
  expect(existsSync(`${now}.ao`)).toBe(false);
  await server.close();
});
