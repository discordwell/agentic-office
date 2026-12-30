// A client that calls a tool ao mcp does not list, as one that remembers an older list does, is told so, and no file is
// touched: "check", once a tool, was answered by an undo of the file's last save.
import { afterEach, expect, test } from "vitest";
import { aoServer } from "./mcp.ts";
import { removeCopies } from "./testing/files.ts";
import { bytesAt, EACH_KIND, LET, put, typed } from "./testing/kinds.ts";

afterEach(removeCopies);

test("a tool that the server does not list is no tool, and the save before it stands", async () => {
  const { service, close } = aoServer({ PATH: "" });
  expect(service.tools.map((t) => t.name)).toEqual(["open", "new", "save", "undo", "bring", "look", "find", "close"]);
  for (const kind of EACH_KIND) {
    const path = put(kind);
    await service.call("open", { path });
    typed(path, LET, "Dunmarrow Sailing 12");
    await service.call("save", { path });
    const saved = bytesAt(path);
    expect(await service.call("check", { path })).toEqual({ text: "ao: no tool check", isError: true });
    expect(bytesAt(path)).toEqual(saved);
  }
  await close();
});
