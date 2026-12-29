// A small workbook for ao's tests, written by the workbook generator into a folder of its own.
import { writeXlsx, XSheet, type XBook } from "@agentic-office/bench/generator/xlsx";
import { written } from "./files.ts";

/** The sheets as `name`, with the names they define, written into a folder of their own. */
export const bookFile = (name: string, sheets: readonly XSheet[], names: XBook["names"] = []): string =>
  written(name, writeXlsx({ title: name, sheets, names, date1904: false }));
