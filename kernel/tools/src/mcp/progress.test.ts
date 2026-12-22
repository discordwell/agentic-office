// What a long call says of how far it is reaches an MCP client that asks for it, in order and before the answer, and no
// other client: the protocol sends progress only for a token the client gave.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { expect, test } from "vitest";
import { serveMcp } from "./index.ts";

/** What a client hears of a call that says two lines before it answers, `asks` for its progress or not. */
async function heardOf(asks: boolean): Promise<string[]> {
  const [server, client] = InMemoryTransport.createLinkedPair();
  const sent: string[] = [];
  const send = server.send.bind(server);
  server.send = (message, options) => {
    if ("method" in message) sent.push(message.method);
    return send(message, options);
  };
  const service = {
    name: "t",
    version: "1",
    instructions: "",
    tools: [{ name: "dig", description: "d", inputSchema: { type: "object" as const, properties: {} } }],
    call: (_: string, __: unknown, tell?: (line: string) => void) => {
      tell?.("1 of 2 dug");
      tell?.("2 of 2 dug");
      return Promise.resolve({ text: "dug", isError: false });
    },
  };
  const served = await serveMcp(service, server);
  const c = new Client({ name: "c", version: "1" });
  await c.connect(client);
  const heard: string[] = [];
  const onprogress = (p: { progress: number; message?: string | undefined }): void =>
    void heard.push(`${p.progress} ${p.message ?? ""}`);
  await c.callTool({ name: "dig", arguments: {} }, undefined, asks ? { onprogress } : {});
  await c.close();
  await served.close();
  return asks ? heard : sent;
}

test("a client that asks hears each line in its order", async () => {
  expect(await heardOf(true)).toEqual(["1 1 of 2 dug", "2 2 of 2 dug"]);
});

test("a client that does not ask is sent none", async () => {
  expect(await heardOf(false)).toEqual([]);
});
