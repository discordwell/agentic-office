// What ao check says of a deck's bytes, a line a finding, against the deck as it was where one is given; no drawer.
import { runAo } from "../cli.ts";
import { written } from "./files.ts";

export async function checkLines(now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Ferry, as it was.pptx", old)];
  const { text } = await runAo(["check", written("Ferry.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
