// ao mcp's server on standard input and output. It says what it is and lists its tools with no format's code loaded; that
// is loaded once a client has the list, so its first call finds it there, or at a call that comes before.
import { serveMcp } from "@agentic-office/tools/mcp";
import type { AoServer } from "./mcp.ts";
import { MCP_FACE } from "./mcp-tools.ts";

/** After the list is answered, so that its bytes are out before the load holds the event loop. */
const LOAD_AFTER_MS = 20;

/**
 * Serves until the client goes. A kill ends it at once: no handler waits for the kernel's work, and a save it cuts
 * leaves the file whole, which the next call on the file reports (ended.ts).
 */
export async function serveAo(load: () => Promise<AoServer>): Promise<void> {
  let loaded: Promise<AoServer> | null = null;
  const ao = (): Promise<AoServer> => {
    loaded ??= load().catch((error: unknown) => {
      // The next call tries again: the folder ao keeps its files in may be there by then.
      loaded = null;
      throw error;
    });
    return loaded;
  };
  await serveMcp({
    ...MCP_FACE,
    listed: () => void setTimeout(() => void ao().catch(() => null), LOAD_AFTER_MS),
    async call(name, args, tell) {
      try {
        return await (await ao()).service.call(name, args, tell);
      } catch (error) {
        return { text: `ao: ${error instanceof Error ? error.message : String(error)}`, isError: true };
      }
    },
  });
  let ending = false;
  const end = async (): Promise<void> => {
    if (ending) return;
    ending = true;
    try {
      await (await loaded)?.close();
    } finally {
      process.exit(0);
    }
  };
  for (const on of ["end", "close"]) process.stdin.on(on, () => void end());
}
