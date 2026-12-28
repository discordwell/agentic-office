// The lines of a slide's file while edits are made on them: each with the edits that wrote it, so that a save's answer and
// a difference find the edit they come from, and two edits that contradict one another are told and neither is lost.
import type { LineBase } from "../types.ts";
import { asLine, type Laid } from "./lines.ts";

/** A line of a slide's file as it will be. */
export interface Entry {
  text: string;
  /** The line of the file given it stands for. */
  readonly laid?: Laid;
  /** What wrote it, in its order. */
  by?: readonly Step[];
  /** How much further in it stands where a move put it. */
  shift?: number;
}

/** An edit as it is made: by its place in the list given, one among the `edits` of a new slide `of` the edit that makes it. */
export interface Step {
  readonly edit: number;
  readonly of?: Step;
}

/** What an edit asks that cannot be done as it is given. */
export class Unmade extends Error {
  readonly code: string;
  /** Of an edit by words: the lines that hold them, or the nearest. */
  readonly lines: readonly LineBase[] | undefined;
  constructor(code: string, said: string, lines?: readonly LineBase[]) {
    super(said);
    this.code = code;
    this.lines = lines;
  }
}

/** Marks a part of the file, its words, its place, a cell, as this edit's; it refuses where another edit has it. */
export type Claim = (what: string, said: string) => void;

export const wrote = (entry: Entry, text: string, step: Step): void =>
  void Object.assign(entry, { text, by: [...(entry.by ?? []).filter((k) => k !== step), step] });

/** A new line, or a row, whose words begin with a name in braces, `{street} 12`: the folder would take that for a line's name. */
export const unnamed = (text: string): string => text.replace(/^(\s*)\{(?=[a-z0-9]+\}(?:\s|$))/u, "$1\\{").replace(/(?<!\\)\| *\{(?=[a-z0-9]+\}(?:\s|$))/gu, "| \\{");

/** The entry's line with this text, as far in as the entry stands now. */
export const lineAs = (entry: Entry, l: Laid, text: string): string => asLine({ pad: " ".repeat(Math.max(0, l.pad.length + (entry.shift ?? 0))), brace: l.brace }, text);
