// Every timeout is declared here. A test checks that each one exceeds the sum of the deadlines beneath it, so a slow
// core gives an UNKNOWN with a way to resolve it, never a client's timeout over a landed write.

export interface Deadline {
  readonly name: string;
  readonly ms: number;
  readonly over: readonly Deadline[];
}

/** A regex search runs in a short-lived worker that is ended at this deadline. */
const regexEval: Deadline = { name: "regexEval", ms: 2_000, over: [] };
const coreOp: Deadline = { name: "coreOp", ms: 5_000, over: [regexEval] };
/** Apply, save and reopen, verify: three core operations. */
const toolHandler: Deadline = { name: "toolHandler", ms: 20_000, over: [coreOp, coreOp, coreOp] };
const socketCall: Deadline = { name: "socketCall", ms: 25_000, over: [toolHandler] };
const mcpServerCall: Deadline = { name: "mcpServerCall", ms: 30_000, over: [socketCall] };

export const TIMEOUTS: {
  readonly regexEval: Deadline;
  readonly coreOp: Deadline;
  readonly toolHandler: Deadline;
  readonly socketCall: Deadline;
  readonly mcpServerCall: Deadline;
} = {
  regexEval,
  coreOp,
  toolHandler,
  socketCall,
  mcpServerCall,
};
