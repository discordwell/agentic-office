// The documents that were there when a session's request came, by the copies the plugin keeps of them: what a change
// has in common with one of them was given, and is no fault of the change.
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { modelOf } from "../xlsx/layout.ts";
import { givenHere } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";

/** Documents of a kind read whole for one line of a check. */
const READ = 6;

export function givenBooks(env: NodeJS.ProcessEnv): WorkbookModel[] {
  const books = [...givenHere(env)].filter(([was]) => kindOf(was) === "workbook").slice(0, READ);
  return books.flatMap(([, copy]) => {
    const read = modelOf(bytesOf(copy));
    return typeof read === "string" ? [] : [read.model];
  });
}
