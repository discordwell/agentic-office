// Loaded into an ao process before its own code (NODE_OPTIONS=--import): the process stops itself (SIGSTOP) the moment
// it has first opened a FIFO named `waiting` to read, as a person's Ctrl-Z may meet it anywhere in its work.
import fs from "node:fs";
import { syncBuiltinESMExports } from "node:module";
import { endsWith } from "./ends-with.ts";

endsWith(process.ppid, process.pid);
const open = fs.openSync;
let stopped = false;
Object.assign(fs, {
  openSync: (path: fs.PathLike, flags: fs.OpenMode = "r", mode?: fs.Mode | null): number => {
    const fd = open(path, flags, mode);
    const reads = Number(flags) === (fs.constants.O_RDONLY | fs.constants.O_NONBLOCK);
    if (!stopped && reads && String(path).endsWith("/waiting")) {
      stopped = true;
      process.kill(process.pid, "SIGSTOP");
    }
    return fd;
  },
});
syncBuiltinESMExports();
