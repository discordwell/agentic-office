// What stands round every call: it works on what it was given as that was when it was made, lets the program's event loop
// turn while it works, and is refused once the signal it was given is aborted.
import { asCall } from "@agentic-office/contracts/turns";
import type { CallOptions, Refused } from "./types.ts";

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** `given`: what the call is of, and `work` gets as copies: a caller may write into its bytes while the event loop turns. */
export async function called<G extends readonly unknown[], T>(options: CallOptions | undefined, given: readonly [...G], work: (...own: G) => Promise<T>): Promise<T | Refused> {
  const signal = options?.signal ?? undefined;
  if (signal !== undefined && !(signal instanceof AbortSignal)) return refused("signal_unread", "`signal` is an AbortSignal, as an AbortController has one.");
  const made = new Map<unknown, unknown>();
  const own = copied(given, made) as [...G];
  const r = await asCall<T, Refused>(signal, () => work(...own), () => refused("stopped", "The call's `signal` stopped it, and nothing of it is kept: the same call made again gives the answer."));
  return typeof r === "object" && r !== null ? handedOver(r, new Map([...made].map(([its, copy]) => [copy, its]))) : r;
}

interface Files {
  readonly file?: Uint8Array;
  readonly cut?: { readonly file: Uint8Array };
}
/**
 * An answer with files of its caller's own, who may write into them: what is held open keeps others. A file that the
 * caller gave, in which nothing was changed, it gets back as the very one.
 */
function handedOver<T extends object>(answer: T, theirs: ReadonlyMap<unknown, unknown>): T {
  const { file, cut }: Files = answer;
  const own = (bytes: Uint8Array): Uint8Array => (theirs.get(bytes) as Uint8Array | undefined) ?? new Uint8Array(bytes);
  return { ...answer, ...(file === undefined ? {} : { file: own(file) }), ...(cut === undefined ? {} : { cut: { ...cut, file: own(cut.file) } }) };
}

/** Plain data copied with its bytes, each once, also where it goes round in a loop; `made`: each copy by what it is of. */
function copied(x: unknown, made: Map<unknown, unknown>): unknown {
  if (typeof x !== "object" || x === null || made.has(x)) return made.get(x) ?? x;
  const keep = <T>(own: T): T => {
    made.set(x, own);
    return own;
  };
  if (x instanceof Uint8Array) return keep(new Uint8Array(x));
  if (Array.isArray(x)) {
    const own = keep<unknown[]>([]);
    for (const one of x as readonly unknown[]) own.push(copied(one, made));
    return own;
  }
  if (Object.getPrototypeOf(x) !== Object.prototype) return x;
  const own = keep<Record<string, unknown>>({});
  for (const [k, one] of Object.entries(x)) own[k] = copied(one, made);
  return own;
}
