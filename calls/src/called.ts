// What stands round every call: it works on what it was given as that was when it was made, lets the program's event loop
// turn while it works, and is refused once the signal it was given is aborted.
import { asCall } from "@agentic-office/contracts/turns";
import type { CallOptions, Refused } from "./types.ts";

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** `given`: what the call is of, and `work` gets as copies: a caller may write into its bytes while the event loop turns. */
export async function called<G extends readonly unknown[], T>(options: CallOptions | undefined, given: readonly [...G], work: (...own: G) => Promise<T>): Promise<T | Refused> {
  const signal = options?.signal ?? undefined;
  if (signal !== undefined && !(signal instanceof AbortSignal)) return refused("signal_unread", "`signal` is an AbortSignal, as an AbortController has one.");
  const theirs = new Map<Uint8Array, Uint8Array>();
  const own = copied(given, theirs) as [...G];
  const r = await asCall<T, Refused>(signal, () => work(...own), () => refused("stopped", "The call's `signal` stopped it, and nothing of it is kept: the same call made again gives the answer."));
  // A file that nothing was changed in comes back as the very one that was given.
  const file = typeof r === "object" && r !== null && "file" in r && r.file instanceof Uint8Array ? theirs.get(r.file) : undefined;
  return file === undefined ? r : Object.assign({}, r, { file });
}

/** Plain data with its bytes copied, each once; `theirs` has the caller's by the copy. */
function copied(x: unknown, theirs: Map<Uint8Array, Uint8Array>): unknown {
  if (x instanceof Uint8Array) {
    const had = [...theirs].find(([, its]) => its === x)?.[0];
    const own = had ?? new Uint8Array(x);
    theirs.set(own, x);
    return own;
  }
  if (Array.isArray(x)) return x.map((one: unknown) => copied(one, theirs));
  if (typeof x !== "object" || x === null || Object.getPrototypeOf(x) !== Object.prototype) return x;
  return Object.fromEntries(Object.entries(x).map(([k, one]) => [k, copied(one, theirs)]));
}
