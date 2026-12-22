// The anchors a file's folder shows, line by line, so a test can hold those of two layouts side by side.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { filesUnder } from "@agentic-office/host/store";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { vi } from "vitest";

const ANCHORED = /^\s*\{([0-9a-z]{6})\} ?(.*)$/u;

/** Every anchored line of the folder's files but the guide, in order: its anchor and the rest of the line. */
export function anchoredLines(file: string): { readonly anchor: string; readonly rest: string }[] {
  return filesUnder(`${file}.ao`)
    .filter((path) => path !== "README.md")
    .sort()
    .flatMap((path) => readFileSync(join(`${file}.ao`, path), "utf8").split("\n"))
    .flatMap((line) => {
      const m = ANCHORED.exec(line);
      return m?.[1] === undefined ? [] : [{ anchor: m[1], rest: m[2] ?? "" }];
    });
}

/** The anchor of the one line that holds these words. */
export function anchorOf(file: string, words: string): string {
  const [line, ...more] = anchoredLines(file).filter((l) => l.rest.includes(words));
  if (line === undefined || more.length > 0) throw new Error(`${words}: not on one line`);
  return line.anchor;
}

const temps: string[] = [];

/** From here on ao runs as on a machine that never opened a file: nothing kept in the temp folder is there. */
export function onAnotherMachine(): void {
  vi.unstubAllEnvs();
  const dir = mkdtempSync(join(tmpdir(), "ao-machine-"));
  temps.push(dir);
  vi.stubEnv("TMPDIR", dir);
}

/** Back on the machine the tests run on, the others' temp folders removed. */
export function backOnThisMachine(): void {
  vi.unstubAllEnvs();
  for (const dir of temps.splice(0)) rmSync(dir, { recursive: true, force: true });
}

/** A part of the file, its main one or `name`, changed as another program changes it. */
export function changedOutside(file: string, change: (xml: string) => string, name?: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["wordprocessing", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = (name ?? mainDocumentPart(opened.doc)) as PartName;
  const read = partXml(opened.doc, part);
  if (read?.ok !== true) throw new Error(`${part} does not read`);
  const text = change(read.xml.text);
  if (text === read.xml.text) throw new Error("the change changed nothing");
  const r = replaceParts(opened.doc, [{ part, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}
