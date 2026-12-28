// What names a line of the folder's files across two layouts of it: the key of a sheet's line, the cells of a look's.
import { cellKey, noteKey, rowKey, type Parsed } from "../../ao/xlsx/index.ts";

export const keyOf = (p: Parsed): string | null =>
  p.kind === "cell" || p.kind === "range"
    ? p.key
    : p.kind === "row"
      ? rowKey(p.row)
      : p.kind === "note"
        ? noteKey(p)
        : null;

/** The cells a line is about, with its rule's kind: `A5:B5`, `validation C2:C9`. */
export const aboutOf = (line: string): string => {
  const rule = /^(?:conditional|validation) .*?(?=: )/iu.exec(line)?.[0];
  return (rule ?? /^(\S+?):?(?=\s)/u.exec(line)?.[1] ?? "").toUpperCase();
};
