// The names an MCP call gives its arguments: the file under `path`, `file_path` or `file`, whichever tool is called, and
// a name no tool has said in the answer, with those it has.
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

function server(): AoServer {
  const s = aoServer({ PATH: "" });
  servers.push(s);
  return s;
}

const notice = (): string => wordFile("Notice.docx", "<w:p><w:r><w:t>Rent rises in May.</w:t></w:r></w:p>");

it.each(["file_path", "file"])("takes a file's path under the name %s in every tool", async (name) => {
  const s = server();
  const file = notice();
  const made = file.replace("Notice", "Made");
  const calls: readonly (readonly [string, Record<string, unknown>])[] = [
    ["open", { fresh: true }],
    ["find", { words: "Rent" }],
    ["check", {}],
    ["save", {}],
    ["look", {}],
    ["undo", {}],
    ["bring", { copies: [file.replace("Notice", "None")] }],
    ["close", {}],
  ];
  const seen: Record<string, boolean> = {};
  await s.service.call("open", { path: file });
  for (const [tool, args] of calls) {
    const byPath = await s.service.call(tool, { ...args, path: file });
    // An answer that stood on the call before it (a folder there or gone) is asked for again from the same start.
    if (tool === "close") await s.service.call("open", { path: file });
    const byName = await s.service.call(tool, { ...args, [name]: file });
    seen[tool] = byName.text === byPath.text && byName.isError === byPath.isError;
  }
  seen["new"] = !(await s.service.call("new", { [name]: made })).isError && mainXml(made) !== "";
  expect(seen).toEqual({
    open: true, find: true, check: true, save: true, look: true, undo: true, bring: true, close: true, new: true,
  });
});

it("names an argument a tool has not, or cannot take as given, beside those it takes", async () => {
  const s = server();
  const file = notice();
  const said = async (tool: string, args: Record<string, unknown>): Promise<string> =>
    (await s.service.call(tool, args)).text;
  expect({
    unknown: await said("open", { filename: file }),
    kind: await said("open", { path: file, fresh: "yes" }),
    missing: await said("close", {}),
    two: await said("save", { path: file, file_path: "/tmp/other.docx" }),
  }).toEqual({
    unknown: "ao: open has no filename; it takes path, and fresh, track or author if you choose",
    kind: "ao: open cannot take fresh as given; it takes path, and fresh, track or author if you choose",
    missing: "ao: close takes path, and discard or original if you choose",
    two: `ao: save works on one file, and path is "${file}" where file_path is "/tmp/other.docx": give path alone`,
  });
});
