// The engine that works formulas out, one for the process and kept warm between calls: it holds nothing of a file, and
// lets the process end.
import { ironCalc, type IronCalc } from "@agentic-office/runtime/calc";

let engine: IronCalc | null = null;
export const calculator = (): IronCalc => (engine ??= ironCalc());
