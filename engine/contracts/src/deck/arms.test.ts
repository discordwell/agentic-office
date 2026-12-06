// An arm file's [domain.deck] table, as smol-toml parses it: a missing key takes pa's value, an
// arm differs from pa in one key (pa-plain's view with pa-noclass's classes), and an unknown key, a second differing
// key and the plain view with classes on are refused.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import { CONTROL_DECK_TABLE, DeckArmTableSchema, deckSwitchesOf } from "./arms.ts";

const parse = (table: unknown) => z.safeParse(DeckArmTableSchema, table);

describe("DeckArmTableSchema", () => {
  it("an empty [domain.deck] table is pa's", () => {
    expect(z.parse(DeckArmTableSchema, {})).toEqual(CONTROL_DECK_TABLE);
  });

  it.each([{ geometry: "boxes" }, { classes: "off" }, { view: "plain", classes: "off" }])(
    "a table that differs from pa in one thing, %o, parses to pa's with that difference",
    (table) => {
      expect(z.parse(DeckArmTableSchema, table)).toEqual({ ...CONTROL_DECK_TABLE, ...table });
    },
  );

  it("a table with an unknown key is refused", () => {
    expect(parse({ thumbnails: true }).success).toBe(false);
  });

  it("a table that differs from pa in two keys is refused", () => {
    expect(parse({ geometry: "boxes", classes: "off" }).success).toBe(false);
  });

  it("the plain view with classes on is refused", () => {
    expect(parse({ view: "plain" }).success).toBe(false);
  });

  it("classes off reaches the view's switches, and so does a geometry", () => {
    const of = (t: object) => deckSwitchesOf(z.parse(DeckArmTableSchema, t)).view;
    expect([of({ classes: "off" }).classes, of({ geometry: "boxes" }).geometry]).toEqual([
      false,
      "boxes",
    ]);
  });
});
