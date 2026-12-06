// doc.render's result: the text every surface reads, exit 3 when the pages were not drawn, and each image the
// session drew, for a client that carries images (ToolCallContext.images).
import type { RenderDrawn } from "@agentic-office/contracts/render";
import { renderDocRender } from "@agentic-office/contracts/results";
import type { CallRenderer, ToolResult } from "@agentic-office/tools";

/** About the most one result holds. */
const BUDGET = 16_000;

/** Base64 through the web's btoa, a slice at a time, so this code needs no Node Buffer. */
function base64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

export function renderedResult(out: RenderDrawn, render: CallRenderer): ToolResult<unknown> {
  const images = out.pngs.map((p) => ({ mime: "image/png" as const, data: base64(p.png) }));
  return {
    output: out.output,
    text: renderDocRender(out.output, BUDGET, render),
    exit: out.output.failed === null ? 0 : 3,
    ...(images.length > 0 ? { images } : {}),
  };
}
