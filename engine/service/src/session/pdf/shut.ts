// A PDF the core refuses at open: an encrypted file it cannot open with an empty password, one that is not a
// PDF, or one past the open limits. Every PDF call on it is refused with what the file is, before the kernel opens
// a draft, so no call on it is a host fault. The object layer alone decides, once per file a session names, and
// only for a file the turn has not opened.
import type { RefusalReason } from "@agentic-office/contracts";
import type { FileId } from "@agentic-office/types";
import { openObjects } from "../../core/pdf/objects/index.ts";
import type { KernelState, Parts } from "../kernel/state.ts";

const seen = new WeakMap<object, Map<FileId, RefusalReason | null>>();

export async function shutRefusal<X extends Parts>(
  s: KernelState<X>,
  file: FileId,
): Promise<RefusalReason | null> {
  if (s.docs.has(file)) return null;
  const known = seen.get(s) ?? new Map<FileId, RefusalReason | null>();
  seen.set(s, known);
  const hit = known.get(file);
  if (hit !== undefined) return hit;
  const head = await s.deps.door.head(file);
  const { bytes } = await s.deps.door.read(file, head.version);
  const r = await openObjects(bytes);
  const reason: RefusalReason | null = r.ok
    ? null
    : r.refusal.reason === "encrypted"
      ? { code: "unsupported_in_v1", capability: "encrypted_pdf", anchor: null }
      : {
          code: "invalid_input",
          issues: [
            {
              path: "doc",
              problem: `the file ${r.refusal.reason === "too_large" ? "is too large" : "does not open as a PDF"}: ${r.refusal.detail}`,
              expected: "a PDF of the session that opens",
              didYouMean: null,
            },
          ],
        };
  known.set(file, reason);
  return reason;
}
