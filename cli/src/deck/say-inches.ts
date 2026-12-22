// A box and a set of slides as the lines of master.md and its receipt write them.
import { ranges, type InchBox } from "@agentic-office/service/ao/deck";

const inch = (v: number): string => (Math.round(v * 100) / 100).toFixed(2);
export const boxSaid = (b: InchBox): string =>
  `x ${inch(b.x)} y ${inch(b.y)} w ${inch(b.w)} h ${inch(b.h)}`;
export const slidesSaid = (ns: readonly number[]): string =>
  `slide${ns.length === 1 ? "" : "s"} ${ranges(ns)}`;
