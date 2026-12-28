// What stands round every call: its options are looked at first, it works on what it was given as that was when it was
// made, lets the program's event loop turn while it works, and is refused once the signal it was given is aborted.
import { asCall } from "@agentic-office/contracts/turns";
import { optionsFault, type CallName } from "./options.ts";
import type { CallOptions, Refused } from "./types.ts";

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

const isBytes = (x: unknown): boolean => x instanceof Uint8Array || x instanceof ArrayBuffer;
/** Which of these is no file's bytes, by the names a caller knows them by: a program may be in no typed language. */
export function notBytes(files: Readonly<Record<string, unknown>>): Refused | null {
  const name = Object.keys(files).find((k) => !isBytes(files[k]));
  return name === undefined ? null : refused("file_unread", `${name === "file" ? "The file is given as its bytes" : `\`${name}\` is the bytes of a file`}, in a Uint8Array.`);
}

/** `given`: what the call is of, and `work` gets as copies: a caller may write into its bytes while the event loop turns. */
export async function called<G extends readonly unknown[], T>(call: CallName, options: CallOptions | undefined, given: readonly [...G], work: (...own: G) => Promise<T>): Promise<T | Refused> {
  const fault = optionsFault(call, options);
  if (fault !== null) return fault;
  const made = new Map<unknown, unknown>();
  const own = copied(given, made) as [...G];
  const r = await asCall<T, Refused>(options?.signal, () => work(...own), () => refused("stopped", "The call's `signal` stopped it, and nothing of it is kept: the same call made again gives the answer."));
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
  const own = (bytes: Uint8Array): Uint8Array => {
    const given = theirs.get(bytes);
    return given instanceof Uint8Array ? given : new Uint8Array(bytes);
  };
  return { ...answer, ...(file === undefined ? {} : { file: own(file) }), ...(cut === undefined ? {} : { cut: { ...cut, file: own(cut.file) } }) };
}

/** Plain data copied with its bytes, each once, also where it goes round in a loop; `made`: each copy by what it is of. */
function copied(x: unknown, made: Map<unknown, unknown>): unknown {
  if (typeof x !== "object" || x === null || made.has(x)) return made.get(x) ?? x;
  const keep = <T>(own: T): T => {
    made.set(x, own);
    return own;
  };
  if (x instanceof Uint8Array || x instanceof ArrayBuffer) return keep(new Uint8Array(x).slice());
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
