// Whose Excel a turn works a workbook's formulas out for, as the policy says.
import type { DocSessionDeps } from "@agentic-office/contracts";
import { AMERICAN, regionFor, type Whose } from "../../core/calc/index.ts";

export function whoseOf({ policy }: DocSessionDeps): Whose {
  const { country = null, now = null } = policy.excelOf ?? {};
  return country === null && now === null ? AMERICAN : { region: country === null ? null : (regionFor(country) ?? null), now };
}
