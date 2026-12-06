// What the host and its worker say to each other, and what a worker module serves.

/**
 * What the module at a host's URL serves through serveWorker. start runs once per worker, with the bytes of the
 * host's files. A handle that throws answers its call as crashed, and that worker is ended.
 */
export interface WorkerModule<I, O> {
  readonly start?: (files: readonly Uint8Array[]) => void | Promise<void>;
  readonly handle: (input: I) => O | Promise<O>;
}
export interface BootData {
  readonly files: readonly string[];
}
export interface Request {
  readonly id: number;
  readonly input: unknown;
}
export type Reply =
  | { readonly kind: "ready" }
  | { readonly kind: "done"; readonly id: number; readonly value: unknown }
  | { readonly kind: "threw"; readonly id: number; readonly error: string };
