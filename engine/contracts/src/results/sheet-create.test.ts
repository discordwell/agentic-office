// doc.create's result for a workbook: it leads to the first write. Its next line is a whole sheet.set call, on the
// workbook's first sheet at the base the END line gives, and the call parses as sheet.set's input.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import type { DraftRev, FileId } from "@agentic-office/types";
import { callRenderer } from "@agentic-office/tools";
import { WORKBOOK_CREATE } from "../tools/create.ts";
import { SheetSetInputSchema } from "../tools/sheet-inputs.ts";
import { SHEET_TOOLS } from "../tools/sheet-tools.ts";
import { renderSheetCreated } from "./sheet-create.ts";

const MCP = callRenderer("mcp", [...SHEET_TOOLS, WORKBOOK_CREATE]);

describe("doc.create's workbook result", () => {
  it("doc.create on a workbook: the next line is a sheet.set call on the first sheet at the base the END line gives", () => {
    const text = renderSheetCreated(
      {
        doc: "Liability model.xlsx",
        file: "f-1" as FileId,
        format: "xlsx",
        draft: 0 as DraftRev,
        sheets: [{ name: "Inputs", used: "" }],
      },
      MCP,
    );
    const lines = text.split("\n");
    const call = /^next: sheet_set (\{.*\}), with /u.exec(
      lines.find((l) => l.startsWith("next: ")) ?? "",
    );
    const sent = z.safeParse(SheetSetInputSchema, JSON.parse(call?.[1] ?? "null"));
    expect({
      sheet: lines.find((l) => l.startsWith("sheet ")),
      call: sent.success ? { base: sent.data.base, sheet: sent.data.sheet } : sent.error.message,
      end: lines.at(-1),
    }).toEqual({
      sheet: 'sheet "Inputs" · no cells',
      call: { base: 0, sheet: "Inputs" },
      end: "END created · draft 0 · use base 0 for your first write",
    });
  });
});
