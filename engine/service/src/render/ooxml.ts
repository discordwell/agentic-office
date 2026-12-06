// A legacy or OpenDocument file as OOXML, through the converter's route. The caller names the format and keeps the
// result.
import type { OoxmlFormat, RenderRefusal } from "@agentic-office/contracts/render";
import { refuse, refused, send } from "./convert.ts";
import type { ConvertTransport } from "./ports.ts";

export type OoxmlResult =
  | { readonly ok: true; readonly to: OoxmlFormat; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly refusal: RenderRefusal };

export interface OoxmlConverter {
  /** The file as `to`. The extension of `name` picks the converter's import filter. */
  toOoxml(
    input: { readonly bytes: Uint8Array; readonly name: string },
    to: OoxmlFormat,
    deadlineMs: number,
  ): Promise<OoxmlResult>;
}

/** A ZIP's local file header: what every OOXML package starts with. */
const isZip = (bytes: Uint8Array): boolean =>
  bytes.length > 4 &&
  bytes[0] === 0x50 &&
  bytes[1] === 0x4b &&
  bytes[2] === 0x03 &&
  bytes[3] === 0x04;

/** How long a busy converter is asked again: its 503 past its cap on conversions at once is `unreachable`. */
const BUSY_WAIT_MS = 30_000;
const BUSY_PAUSE_MS = 2_000;

/**
 * The conversion, asked again 2 s apart while the converter answers busy (refused as `unreachable`), for up to 30 s
 * and half the deadline, so the last ask keeps the other half: a burst of conversions waits its turn.
 */
export async function ooxmlWhenFree(
  converter: OoxmlConverter,
  input: { readonly bytes: Uint8Array; readonly name: string },
  to: OoxmlFormat,
  deadlineMs: number,
): Promise<OoxmlResult> {
  const start = performance.now();
  const busyEnd = start + Math.min(deadlineMs / 2, BUSY_WAIT_MS);
  let result = await converter.toOoxml(input, to, deadlineMs);
  while (!result.ok && result.refusal.code === "unreachable") {
    if (performance.now() + BUSY_PAUSE_MS >= busyEnd) return result;
    await new Promise((done) => setTimeout(done, BUSY_PAUSE_MS));
    const left = Math.floor(start + deadlineMs - performance.now());
    if (left <= 0) return result;
    result = await converter.toOoxml(input, to, left);
  }
  return result;
}

export function ooxmlConverter(transport: ConvertTransport): OoxmlConverter {
  return {
    async toOoxml(input, to, deadlineMs) {
      const answer = await send(transport, to, input, [], deadlineMs);
      const refusal = refused(answer, deadlineMs);
      if (refusal !== null) return refusal;
      if (!("status" in answer)) return refuse("bad_answer", "no answer");
      if (!isZip(answer.bytes))
        return refuse(
          "bad_answer",
          `HTTP 200, ${answer.bytes.length} bytes of ${answer.contentType ?? "no type"}, not an OOXML package`,
        );
      return { ok: true, to, bytes: answer.bytes };
    },
  };
}
