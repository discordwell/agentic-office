// An Excel table as the reader holds it (sml/tables.ts), apart from model.ts.
import type { PartName, RangeAt } from "@agentic-office/types";

export interface TableModel {
  readonly name: string;
  readonly part: PartName;
  readonly range: RangeAt;
  readonly header: boolean;
  readonly totals: boolean;
  /** Its tableStyleInfo's name, "TableStyleMedium2"; null when it names none. */
  readonly style: string | null;
  /**
   * The name of the query table that fills it (ECMA-376 Part 1), a defined name Excel needs over exactly the
   * table's range: it refuses to open the file when they part. Null when no query table fills it.
   */
  readonly query: string | null;
  /** Per column, whether it names a total for the totals row: a function, a formula or a label. */
  readonly namesTotal: readonly boolean[];
  /** calculated: calculatedColumnFormula, written for the column's first data row. */
  readonly columns: readonly {
    readonly id: number;
    readonly name: string;
    readonly calculated: string | null;
    readonly totalsFunction: string | null;
    readonly totalsFormula: string | null;
  }[];
}
