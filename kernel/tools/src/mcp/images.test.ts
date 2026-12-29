// A result's images reach an MCP client: the server sends each after the text as image content.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { describe, expect, test } from "vitest";
import { serveMcp, type McpAnswer } from "./index.ts";

/** A 1 × 1 PNG's first bytes, base64: what the test sends, not a picture anyone looks at. */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB";

async function answered(answer: McpAnswer): Promise<unknown> {
  const [server, client] = InMemoryTransport.createLinkedPair();
  const served = await serveMcp(
    {
      name: "t",
      version: "1",
      instructions: "",
      tools: [
        {
          name: "doc_render",
          description: "d",
          inputSchema: { type: "object", properties: {} },
        },
      ],
      call: () => Promise.resolve(answer),
    },
    server,
  );
  const c = new Client({ name: "c", version: "1" });
  await c.connect(client);
  const r = await c.callTool({ name: "doc_render", arguments: {} });
  await c.close();
  await served.close();
  return r.content;
}

describe("images in a tool result", () => {
  test("go after the text as MCP image content", async () => {
    expect(await answered({ text: "RENDERED", isError: false, images: [PNG] })).toEqual([
      { type: "text", text: "RENDERED" },
      { type: "image", data: PNG, mimeType: "image/png" },
    ]);
  });

  test("an answer with none is its text alone", async () => {
    expect(await answered({ text: "RENDERED", isError: false })).toEqual([
      { type: "text", text: "RENDERED" },
    ]);
  });
});
