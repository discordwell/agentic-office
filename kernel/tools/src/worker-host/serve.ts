// The worker's side of the host: a module that workerHost starts awaits serveWorker at its top level. It reads the
// files the host was given, hands them to start(), and answers each request with handle(). A start that throws ends
// the worker, and the call waiting on it answers crashed.
import { readFileSync } from "node:fs";
import { parentPort, workerData } from "node:worker_threads";
import type { BootData, Reply, Request, WorkerModule } from "./protocol.ts";

export async function serveWorker<I, O>(mod: WorkerModule<I, O>): Promise<void> {
  const port = parentPort;
  if (port === null) throw new Error("serveWorker runs only in a worker that workerHost started");
  const boot = workerData as BootData;
  await mod.start?.(boot.files.map((f) => new Uint8Array(readFileSync(new URL(f)))));
  const send = (reply: Reply): void => port.postMessage(reply);
  port.on("message", (req: Request) => {
    void Promise.resolve()
      .then(() => mod.handle(req.input as I))
      .then(
        (value) => send({ kind: "done", id: req.id, value }),
        (error: unknown) => send({ kind: "threw", id: req.id, error: String(error) }),
      );
  });
  send({ kind: "ready" });
}
