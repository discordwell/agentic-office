// The errors a command answers in a sentence of their own: any other is a fault, of ao's own or of the machine it runs on.
import { ChangedInStore, NotTakenByStore, PartNotRead } from "@agentic-office/host/door";
import { StateDamaged } from "@agentic-office/host/state";
import { StillWritten } from "./ended.ts";
import { barredAt } from "./no-access.ts";

const ANSWERS = [ChangedInStore, NotTakenByStore, PartNotRead, StateDamaged, StillWritten];

/** What stops a verb with a sentence of its own, exit 1. */
export const isAnswer = (error: unknown): error is Error =>
  error instanceof Error && ANSWERS.some((known) => error instanceof known);

/** Whether a command has its own words for the error, no-access.ts's among them. */
export const hasAnswer = (error: unknown): boolean => isAnswer(error) || barredAt(error) !== null;
