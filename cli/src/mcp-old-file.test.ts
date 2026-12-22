// ao mcp over a file of an older form or a list, which ao lays out no more than its command does.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { aoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("ao mcp's tools answer an old file or a list with the line that makes one of today's form, and new takes its settings", async () => {
  const { service, close } = aoServer({ PATH: "" });
  const list = written("stock.csv", new TextEncoder().encode("Item,Qty\nRope,3\n"));
  const opened = await service.call("open", { path: list });
  expect(opened.isError).toBe(true);
  expect(opened.text).toContain(`stock.csv is a list in plain text, which ao does not lay out or change. Make a workbook from it, which leaves it as it is, and work in that: ao new "${join(dirname(list), "stock.xlsx")}" --from "${list}"`);
  const made = await service.call("new", { path: join(dirname(list), "stock.xlsx"), from: `${list} · no header` });
  expect(made.text).toContain("2 rows, with no header, 2 columns");
  await close();
});
