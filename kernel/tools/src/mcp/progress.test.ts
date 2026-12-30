// What a long call says of how far it is reaches an MCP client that asks for it, in order and before the answer, and no other: the protocol sends progress only for a token that the client gave.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { expect, test } from "vitest";
import { serveMcp } from "./index.ts";

/** What a client hears of a call that says two lines before it answers, and the notices sent, where it `asks` for progress or not. */
async function heardOf(asks: boolean): Promise<string[]> {
  const [server, client] = InMemoryTransport.createLinkedPair();
  const out: string[] = [];
  const send = server.send.bind(server);
  server.send = (message, options) => {
    if ("method" in message) out.push(message.method);
    return send(message, options);
  };
  const call = (_: string, __: unknown, tell?: (line: string) => void): Promise<{ text: string; isError: boolean }> => {
    for (const line of ["1 of 2 dug", "2 of 2 dug"]) tell?.(line);
    return Promise.resolve({ text: "dug", isError: false });
  };
  const served = await serveMcp({ name: "t", version: "1", instructions: "", tools: [{ name: "dig", description: "d", inputSchema: { type: "object", properties: {} } }], call }, server);
  const c = new Client({ name: "c", version: "1" });
  await c.connect(client);
  await c.callTool({ name: "dig", arguments: {} }, undefined, asks ? { onprogress: (p) => void out.push(`${p.progress} ${p.message ?? ""}`) } : {});
  await c.close();
  await served.close();
  return out;
}

test("a client that asks hears each line in its order, and one that does not is sent none", async () => {
  expect((await heardOf(true)).filter((l) => !l.startsWith("notifications"))).toEqual(["1 1 of 2 dug", "2 2 of 2 dug"]);
  expect(await heardOf(false)).toEqual([]);
});
