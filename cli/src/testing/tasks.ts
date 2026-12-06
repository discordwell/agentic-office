// The dev tasks' folder, for ao's tests that read a task's file. It lives apart from files.ts so a test that reads
// none of them needs nothing under bench.
import { join } from "node:path";

/** The dev tasks' folder. */
export const TASKS: string = join(import.meta.dirname, "../../../bench/tasks/dev");
