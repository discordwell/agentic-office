// What ao says of a deck's line, as a sentence for a program, which has no folder, no file of lines and no next save.
import { sentence } from "../said.ts";
import type { Laid } from "./lines.ts";

export const problemSaid = (why: string, _lines: readonly Laid[]): string => sentence(why);
