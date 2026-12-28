// Word's switches, which reach the session through DocPolicy.docArm.

export interface DocArmSwitches {
  /** T2 finish-with-writes: doc.finish may go in the message of the writes it claims. */
  readonly finishWithWrites: boolean;
  /** Marks in the line view: lines show bold, italic and the other run marks, and writes take them. */
  readonly lineMarks: boolean;
}

/** What every caller that names no arm gets. */
export const CONTROL_SWITCHES: DocArmSwitches = { finishWithWrites: false, lineMarks: true };
