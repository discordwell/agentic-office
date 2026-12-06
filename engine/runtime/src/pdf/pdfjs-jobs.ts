// What PDF.js's worker answers for one file: SecondReader.read's result. Pages are 0-based.
import type { SecondReader } from "@agentic-office/contracts";

export type SecondRead = Awaited<ReturnType<SecondReader["read"]>>;
