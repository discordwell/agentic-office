// The one client of the converter's route: no other product file names it. An office file goes in with
// a target and a deadline; a PDF that carries the target's mark comes out, or a refusal. ooxml.ts, the route's other
// use, sends through the same `send`.
import type {
  ConvertResult,
  ConvertTarget,
  OfficeConverter,
  RenderRefusal,
  RenderRefusalCode,
} from "@agentic-office/contracts/render";
import { carries, isPdf } from "./marks.ts";
import type { ConvertTransport, FormField, TransportAnswer } from "./ports.ts";
import { DOCUMENT_FIELD, REFUSED_STATUSES, TARGETS, type TargetRow } from "./targets.ts";

/** The converter's route: POST /convert/<format>. */
export const ROUTE = "/convert/";

export type { ConvertInput, OfficeConverter } from "@agentic-office/contracts/render";

/** "Q3 Report.DOCX" sends as "document.docx", so the converter's logs never hold a person's file name. */
export function sentName(name: string): string {
  const extension = /\.([A-Za-z0-9]{1,8})$/.exec(name)?.[1];
  return extension === undefined ? "document" : `document.${extension.toLowerCase()}`;
}

/** A refusal, as every result of the route can carry it. */
export type Refused = { readonly ok: false; readonly refusal: RenderRefusal };

export const refuse = (code: RenderRefusalCode, detail: string): Refused => ({
  ok: false,
  refusal: { code, detail },
});

/** One request of the route: the file first, then the text fields. */
export function send(
  transport: ConvertTransport,
  format: string,
  input: { readonly bytes: Uint8Array; readonly name: string },
  fields: readonly FormField[],
  deadlineMs: number,
): Promise<TransportAnswer> {
  return transport.send({
    path: `${ROUTE}${format}`,
    form: [
      { name: DOCUMENT_FIELD, file: { bytes: input.bytes, name: sentName(input.name) } },
      ...fields,
    ],
    deadlineMs,
  });
}

/** The status of a file that did not load (REFUSED_STATUSES). */
const NOT_OPENED = 422;

/** The refusal an answer that is not a 200 means, or null for a 200. */
export function refused(answer: TransportAnswer, deadlineMs: number): Refused | null {
  if ("timedOut" in answer) return refuse("deadline", `no answer within ${deadlineMs} ms`);
  if ("unreachable" in answer) return refuse("unreachable", "the converter was not reached");
  if (answer.status === 200) return null;
  if (answer.status === NOT_OPENED) return refuse("load_failed", "LibreOffice does not open this file");
  const what = `HTTP ${answer.status}, ${answer.bytes.length} bytes of ${answer.contentType ?? "no type"}`;
  // The converter's 503 is its cap on conversions at once: a caller tries again.
  const busy =
    answer.status === 503
      ? ": the converter is busy with other conversions; try again in a minute"
      : "";
  return refuse(REFUSED_STATUSES.get(answer.status) ?? "bad_answer", `${what}${busy}`);
}

function judge(
  target: ConvertTarget,
  row: TargetRow,
  answer: TransportAnswer,
  deadlineMs: number,
): ConvertResult {
  const refusal = refused(answer, deadlineMs);
  if (refusal !== null || !("status" in answer))
    return refusal ?? refuse("bad_answer", "no answer");
  const what = `HTTP ${answer.status}, ${answer.bytes.length} bytes of ${answer.contentType ?? "no type"}`;
  if (!isPdf(answer.bytes)) return refuse("bad_answer", `${what}, not a PDF`);
  if (!carries(answer.bytes, row.mark))
    return refuse(
      "unsupported_target",
      `${what}: a PDF without the ${row.mark} mark ${target} asks for`,
    );
  return { ok: true, target, pdf: answer.bytes };
}

export function officeConverter(transport: ConvertTransport): OfficeConverter {
  return {
    async convert(input, target, deadlineMs) {
      const row = TARGETS[target];
      const answer = await send(transport, row.format, input, row.fields, deadlineMs);
      return judge(target, row, answer, deadlineMs);
    },
  };
}
