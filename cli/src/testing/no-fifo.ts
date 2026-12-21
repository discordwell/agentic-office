// Loaded into an ao process before its own code (NODE_OPTIONS=--import): the program that makes a FIFO is refused under
// the folder NO_FIFO_UNDER, as a file system that has none (FAT, some network folders) refuses it. "/" refuses it
// everywhere, as on a machine without the program.
import child from "node:child_process";
import { syncBuiltinESMExports } from "node:module";

const run = child.execFileSync;
const under = process.env["NO_FIFO_UNDER"] ?? "/";
const refusing = (program: string, args: readonly string[], options: object): unknown => {
  if (program.endsWith("/mkfifo") && args.some((path) => path.startsWith(under)))
    throw new Error(`mkfifo: cannot create fifo under ${under}: Operation not permitted`);
  return run(program, args, options);
};
Object.assign(child, { execFileSync: refusing });
syncBuiltinESMExports();
