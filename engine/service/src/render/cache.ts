// One conversion at a time, and none twice: a second look at a draft whose bytes did not change answers from the
// last conversions, so it costs no conversion. A host wraps its converter once. The cache compares bytes, not a hash
// of them, and keeps only what converted.
import type {
  ConvertResult,
  ConvertTarget,
  OfficeConverter,
} from "@agentic-office/contracts/render";

/** The conversions kept: the turn's base and its latest drafts, and the few a deck's notes pages take. */
const KEEP = 8;

interface Kept {
  readonly target: ConvertTarget;
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly result: ConvertResult;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

const extension = (name: string): string => /\.[^.]*$/u.exec(name)?.[0].toLowerCase() ?? "";

export function cachedConverter(converter: OfficeConverter): OfficeConverter {
  const kept: Kept[] = [];
  let queue: Promise<unknown> = Promise.resolve();
  const convert = async (
    input: Parameters<OfficeConverter["convert"]>[0],
    target: ConvertTarget,
    deadlineMs: number,
  ): Promise<ConvertResult> => {
    const hit = kept.find(
      (k) =>
        k.target === target &&
        extension(k.name) === extension(input.name) &&
        sameBytes(k.bytes, input.bytes),
    );
    if (hit !== undefined) return hit.result;
    const result = await converter.convert(input, target, deadlineMs);
    if (result.ok) {
      kept.unshift({ target, name: input.name, bytes: input.bytes.slice(), result });
      kept.length = Math.min(kept.length, KEEP);
    }
    return result;
  };
  return {
    convert(input, target, deadlineMs) {
      const next = queue.then(
        () => convert(input, target, deadlineMs),
        () => convert(input, target, deadlineMs),
      );
      queue = next.catch(() => undefined);
      return next;
    },
  };
}
