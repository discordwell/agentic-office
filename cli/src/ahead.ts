// This program as a command, for what it runs in a process of its own.
import { isSea } from "node:sea";

/** The single executable, or Node with its script. */
export const self = (): string[] => (isSea() ? [process.execPath] : [process.execPath, ...process.execArgv, process.argv[1] ?? ""]);
