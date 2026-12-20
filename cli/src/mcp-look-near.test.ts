// The MCP look tool takes `near`, as the command line's `ao look --near` does: listed in the tool's input, and its
// answer on a deck the command line's own list of the pieces whose ink lies that near a slide's edge.
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { ao } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

it("lists near among look's inputs and answers it on a deck as the command line does", async () => {
  const s = aoServer({ PATH: "" });
  servers.push(s);
  const look = s.service.tools.find((t) => t.name === "look");
  expect(Object.keys((look?.inputSchema as { properties?: object }).properties ?? {})).toContain("near");
  const file = written("edge check.pptx", generatedDeck("briefing.6"));
  const cli = await ao("look", file, "--near", "0.5");
  expect(cli.exit).toBe(0);
  const answer = await s.service.call("look", { path: file, near: 0.5 });
  expect({ isError: answer.isError, text: answer.text }).toEqual({ isError: false, text: cli.text });
  const book = await s.service.call("look", { path: "sums.xlsx", near: 0.5 });
  expect(book.text).toBe("ao: near lists a deck's pieces, and sums.xlsx is not one");
});
