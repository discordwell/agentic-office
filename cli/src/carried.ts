// The drawings an MCP answer carries. On the command line a look or a save names its PNG files, and a model reads
// them in a turn of its own. Over MCP the answer carries them as images after its text; the text leaves out its words
// that ask for a read, says which images follow, and names the drawings it does not carry in one line to read.
import { existsSync, readFileSync } from "node:fs";
import { basename } from "node:path";
import type { McpAnswer } from "@agentic-office/tools/mcp";
import type { Said } from "./verbs.ts";

/**
 * The most images one answer carries. Claude Code 2.1.325 counts an image as 1,600 tokens of its 25,000-token bound on
 * an MCP answer, and leaves out what passes it: eight leave about 12,000 tokens for the text. A slide drawn 1,000 px
 * wide costs about 750 tokens and a page about 1,030, as a Read of its file does.
 */
export const ANSWER_IMAGES = 8;

export function answerOf(s: Said): McpAnswer {
  const isError = s.exit === 2;
  // A deck save's second pass clears the first pass's drawings: a file gone is neither carried nor named.
  const drawn = (s.drawn?.paths ?? []).filter((p) => existsSync(p));
  if (s.drawn === undefined || drawn.length === 0) return { text: s.text, isError };
  const carried = drawn.slice(0, ANSWER_IMAGES);
  const rest = drawn.slice(ANSWER_IMAGES);
  const text = s.drawn.read === "" ? s.text : s.text.replaceAll(s.drawn.read, "");
  const which = rest.length === 0 ? "these drawings" : `${carried.length} of these drawings`;
  const names = carried.map((p) => basename(p)).join(", ");
  const lines = [
    `The images after this text are ${which}, in this order: ${names}.`,
    ...(rest.length === 0 ? [] : [`Read these to see the others: ${rest.join(" ")}`]),
  ];
  return {
    text: [text, ...lines].join("\n"),
    isError,
    images: carried.map((p) => readFileSync(p).toString("base64")),
  };
}
