// What a table edit is refused with where its op does not fit the table it names.
import type { RefusalReason } from "@agentic-office/contracts";

/** Why a table keeps its last row or column: `field` the op's that would delete it. */
export const only = (index: number, field: string, why: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: why,
      expected: "delete the whole table with doc.delete",
      didYouMean: null,
    },
  ],
});

/** Why a row or column added with `got` cells is not one of the table's, which has `want`. */
export const counted = (
  index: number,
  field: string,
  got: number,
  want: number,
  what: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: `${got} cells`,
      expected: `${want} cells, one per ${what}`,
      didYouMean: null,
    },
  ],
});
