// The bring: other copies' tracked changes and comments brought into a Word file, checked before it is returned.
export { bringCopies, type BringOutcome, type CopyFile } from "./bring.ts";
export { takeComments, threadsOf, type TakeAsk, type Taken, type TakeOutcome } from "./take.ts";
export type { Said, Stamp } from "./aside.ts";
export { asideIn, asideNamed, setAsides, type SetAside } from "./set-asides.ts";
export {
  leaveChanges,
  type LeaveAsk,
  type LeaveOutcome,
  type Left as LeftChange,
} from "./leave.ts";
export type { BringReport, ChangeSaid, Count, Failed, Left } from "./report.ts";
