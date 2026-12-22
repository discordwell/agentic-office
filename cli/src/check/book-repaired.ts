// What Excel repairs or takes out as it opens the workbook, whichever program wrote it, where the old file had it not.
import { repairedIn, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type BookLook } from "./parts.ts";

export const repaired = (at: BookLook): Finding[] => fresh(at, repairedIn);
