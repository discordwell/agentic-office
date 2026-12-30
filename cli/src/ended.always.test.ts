// A save, an undo or a bring of a file waits for one that another call makes of it. Two at once each read the file and
// its folder as the other left them half written: the folder then kept the old words, and the next save wrote them back.
import { afterEach, expect, test } from "vitest";
import { runAo, withStore } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { ao, bytesAt, folderText, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";

afterEach(removeCopies);

test("a save writes nothing while another call writes the file, says so at its limit, and works on what that call left", () =>
  onEachKind(async (kind) => {
    const path = put(kind);
    await ao("open", path);
    typed(path, LET, "Dunmarrow Sailing 12");
    const gate = Promise.withResolvers<undefined>();
    const begun = Promise.withResolvers<undefined>();
    const first = withStore("save", path, async () => (begun.resolve(undefined), await gate.promise, { exit: 0, text: "" }), { PATH: "" });
    await begun.promise;
    const late = await runAo(["save", path], { PATH: "", AO_LIMIT_S: "0.1" });
    expect(late).toEqual({ exit: 1, text: expect.stringMatching(new RegExp(`^Nothing done: an ao save of ${KINDS[kind].name} runs in process \\d+ `, "u")) });
    const next = ao("save", path);
    await new Promise((r) => setTimeout(r, 200));
    expect([bytesAt(path), folderText(path).includes("Dunmarrow Sailing 12")]).toEqual([KINDS[kind].bytes, true]);
    gate.resolve(undefined);
    expect([(await first).exit, (await next).exit, folderText(path).includes(LET)]).toEqual([0, 0, false]);
    expect((await ao("save", path)).text).toMatch(/^Nothing to save/u);
  }));
