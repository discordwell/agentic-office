import type { PackageRefusal } from "@agentic-office/contracts";

/** Thrown where a version of a file does not open, with what the package's reader said of it. */
export class Unopened extends Error {
  readonly refusal: PackageRefusal;
  constructor(which: string, refusal: PackageRefusal) {
    super(`${which} does not open: ${refusal.detail}`);
    this.refusal = refusal;
  }
}
