// ao as a command in a process of its own, for tests of what only a process shows.
import { builtAo } from "./built.ts";

const MAIN = builtAo();

/** ao as a command, as a server's save starts it in a process of its own. */
export const AO_COMMAND: readonly string[] = [process.execPath, MAIN];

/** A command's output without the lines it prints as it goes on a loaded machine, "12 s: … is being saved": its answer alone. */
export const answerIn = (printed: string): string => printed.replace(/^\d+ s: .* is being saved.*\n/gmu, "");

/** No renderer, and an answer within 30 s. */
export const COMMAND_ENV = { PATH: "", AO_LIMIT_S: "30" };

/**
 * The most a test of one save by command takes: its answer, the wait, and each process's start on a loaded machine. A
 * test of two saves takes twice this.
 */
export const SAVE_MS = 75_000;
