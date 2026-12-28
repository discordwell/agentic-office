// Files that open only with a password: ao reads none, and nothing is wrong with one. A file that asked for one and asks
// no more is open to whoever it is sent to.
import { formOf } from "@agentic-office/service/ao/from-old";
import type { Finding } from "@agentic-office/service/ao/check";
import type { FileKind } from "@agentic-office/service/ao/found";
import { PARTS, type Part } from "./parts.ts";

const PROGRAMS: Readonly<Record<FileKind, string>> = { docx: "Word", workbook: "Excel", pptx: "PowerPoint", pdf: "a PDF reader" };

/** A file under a password, or encrypted in a way ao does not read, which may open well elsewhere. */
export const underPassword = (kind: FileKind, why: string): Finding => ({
  ...{ key: "not read", at: "the file", rank: 1 },
  seen: `nothing in it was checked, as ao does not read it: ${why}`,
  fix: `Open it in ${PROGRAMS[kind]} and look yourself, or check a copy saved without the password`,
});

/** A file that opens for anybody, and as it was only with a password. */
export const PASSWORD_GONE: Finding = {
  ...{ key: "password gone", at: "the file", rank: 2 },
  seen: "it opens for anybody now, and as it was only with a password",
  fix: "Set the password on it again, or say in your reply that it has none any more",
};

const isLocked = (bytes: Uint8Array): boolean => formOf(bytes) === "locked";

/** The parts of an Office file's check. Of one under a password there is nothing to look for, and one that was is known by that alone. */
export function officeParts(kind: FileKind, old: Uint8Array | null, bytes: Uint8Array, partsOf: (old: Uint8Array | null) => readonly Part[]): readonly Part[] {
  if (isLocked(bytes)) return PARTS[kind].map((_, i) => () => (i === 0 ? [underPassword(kind, "it opens only with a password")] : []));
  if (old === null || !isLocked(old)) return partsOf(old);
  const [first, ...rest] = partsOf(null);
  return [
    async () => {
      const found = (await first?.()) ?? null;
      return found === null ? null : [...found, PASSWORD_GONE];
    },
    ...rest,
  ];
}
