// Tools served over MCP: the stdio server an agent such as Claude Code loads. It lists each tool with its JSON Schema
// and no output schema, and answers each call with the rendered text, so the model reads the outcome first and last
// and the END line, then the result's images, if any.
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import type { Transport } from "@modelcontextprotocol/sdk/shared/transport.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import type { JsonSchema } from "@agentic-office/ids";

export interface McpTool {
  /** The wire name. */
  readonly name: string;
  readonly description: string;
  /** The tool's input schema, an object at the root. */
  readonly inputSchema: JsonSchema;
}
export interface McpAnswer {
  readonly text: string;
  /** PNGs, base64, after the text. */
  readonly images?: readonly string[];
  /** Only for a call the host could not run: a refusal or an UNKNOWN is a result the model reads. */
  readonly isError: boolean;
}
export interface McpService {
  readonly name: string;
  readonly version: string;
  /** Returned as the server's instructions at initialize. */
  readonly instructions: string;
  /** Read at every tools/list, so a service whose list changes answers with the list as it is then. */
  readonly tools: readonly McpTool[];
  /** The list changes while the server runs: the server says so at initialize, and toolsChanged() tells the client. */
  readonly listChanged?: boolean;
  /** Told each time the tools are listed, as the answer goes out. */
  listed?(): void;
  /** `tell`: hears each line a long call says of how far it is, where the client asked for them. */
  call(
    name: string,
    args: Readonly<Record<string, unknown>>,
    tell?: (line: string) => void,
  ): Promise<McpAnswer>;
}

/** Serves on standard input and output unless a transport is given, as a test's in-memory pair is. */
export async function serveMcp(
  service: McpService,
  transport: Transport = new StdioServerTransport(),
): Promise<{ close(): Promise<void>; toolsChanged(): Promise<void> }> {
  const server = new Server(
    { name: service.name, version: service.version },
    {
      capabilities: { tools: service.listChanged === true ? { listChanged: true } : {} },
      instructions: service.instructions,
    },
  );
  server.setRequestHandler(ListToolsRequestSchema, () => {
    service.listed?.();
    return Promise.resolve({
      tools: service.tools.map((t) => ({
        name: t.name,
        description: t.description,
        inputSchema: { ...t.inputSchema, type: "object" as const },
      })),
    });
  });
  server.setRequestHandler(CallToolRequestSchema, async (req, { sendNotification }) => {
    const token = req.params._meta?.progressToken;
    let progress = 0;
    const tell = (message: string): void => {
      if (token === undefined) return;
      const params = { progressToken: token, progress: ++progress, message };
      // A client that is gone hears nothing, and its call ends as it would.
      void sendNotification({ method: "notifications/progress", params }).catch(() => {});
    };
    const answer = await service.call(req.params.name, req.params.arguments ?? {}, tell);
    const images = (answer.images ?? []).map((data) => ({
      type: "image" as const,
      data,
      mimeType: "image/png",
    }));
    return {
      content: [{ type: "text" as const, text: answer.text }, ...images],
      isError: answer.isError,
    };
  });
  await server.connect(transport);
  return { close: () => server.close(), toolsChanged: () => server.sendToolListChanged() };
}
