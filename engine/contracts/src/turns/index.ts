// @agentic-office/contracts/turns: long work that gives way. A call of a program may take seconds over a long file; it
// lets the program's event loop turn between its steps, so that others are served meanwhile and a signal to stop can
// arrive. A long loop is a generator that yields between its steps: `inTurns` runs it so in a call, and `atOnce` where
// nobody waits, as in a command.
import { AsyncLocalStorage } from "node:async_hooks";

/** Work in steps, which may give way at each yield. */
export type Steps<T> = Generator<undefined, T, undefined>;

/** Thrown where a call gives way and its signal says to stop. */
class Stopped extends Error {}

/** So many milliseconds a call works before it gives way at the next step. */
const LONGEST = 25;

interface Call {
  readonly signal: AbortSignal | undefined;
  /** When the event loop turned last. */
  turned: number;
  /** What is undone once the call has stopped. */
  readonly undo: (() => unknown)[];
}
const CALLS = new AsyncLocalStorage<Call>();

/**
 * Runs a call of a program: what it does gives way, and once `signal` is aborted the answer is what `stopped` gives. A
 * call made in another one is a part of that one, and stops with it.
 */
export async function asCall<T, S>(signal: AbortSignal | undefined, work: () => Promise<T>, stopped: () => S): Promise<T | S> {
  if (CALLS.getStore() !== undefined) return work();
  for (;;) {
    try {
      return await run(signal, work);
    } catch (e) {
      if (!(e instanceof Stopped)) throw e;
      if (signal?.aborted === true) return stopped();
      // It waited for work that another call had begun, and that one was stopped: it does the work itself.
    }
  }
}

/** The answer comes at once when the signal does, also where the call waits for work that another one began. */
async function run<T>(signal: AbortSignal | undefined, work: () => Promise<T>): Promise<T> {
  if (signal?.aborted === true) throw new Stopped();
  const call: Call = { signal, turned: performance.now(), undo: [] };
  const done = CALLS.run(call, async () => {
    try {
      return await work();
    } catch (e) {
      if (e instanceof Stopped) for (const undo of call.undo) undo();
      throw e;
    }
  });
  if (signal === undefined) return done;
  let stop = (): void => undefined;
  const stopped = new Promise<never>((_, reject) => {
    stop = () => reject(new Stopped());
  });
  signal.addEventListener("abort", stop, { once: true });
  try {
    return await Promise.race([done, stopped]);
  } finally {
    signal.removeEventListener("abort", stop);
  }
}

/** What to undo of the call this is part of, should it be stopped. */
export function whenStopped(undo: () => unknown): void {
  CALLS.getStore()?.undo.push(undo);
}

const isDue = (call: Call | undefined): call is Call => call !== undefined && performance.now() - call.turned >= LONGEST;

async function turn(call: Call): Promise<void> {
  await new Promise((resolve) => setImmediate(resolve));
  call.turned = performance.now();
  if (call.signal?.aborted === true) throw new Stopped();
}

/** Lets the event loop turn, where the call has worked long enough since it last did; nothing outside a call. */
export async function giveWay(): Promise<void> {
  const call = CALLS.getStore();
  if (isDue(call)) await turn(call);
}

export function atOnce<T>(steps: Steps<T>): T {
  for (;;) {
    const step = steps.next();
    if (step.done === true) return step.value;
  }
}

export async function inTurns<T>(steps: Steps<T>): Promise<T> {
  const call = CALLS.getStore();
  for (;;) {
    const step = steps.next();
    if (step.done === true) return step.value;
    if (isDue(call)) await turn(call);
  }
}
