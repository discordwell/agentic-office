// ao bring through ao mcp: the bring tool takes the file's path and the copies' paths, typed as the other tools'
// inputs are, and answers with the receipt; a call without copies is told what bring takes.
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';
const p = (body: string): string => `<w:p>${body}</w:p>`;
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;

it("brings a copy's changes through the bring tool", async () => {
  const s = aoServer({});
  servers.push(s);
  const tool = s.service.tools.find((t) => t.name === "bring");
  expect(
    Object.keys((tool?.inputSchema as { properties?: object } | undefined)?.properties ?? {}),
  ).toEqual(["path", "copies", "only"]);
  const file = wordFile("Rules.docx", p(r("Juniors row only with a coach on the bank.")));
  const copy = wordFile(
    "Rules (Tobin).docx",
    p(
      `${r("Juniors row only with a coach")}<w:del w:id="9" ${TOBIN}><w:r><w:delText xml:space="preserve"> on the bank</w:delText></w:r></w:del>${r(".")}`,
    ),
  );
  const refused = await s.service.call("bring", { path: file });
  expect(refused.text).toContain("bring takes path and copies");
  const answer = await s.service.call("bring", { path: file, copies: [copy] });
  expect(answer.text).toContain("- Rules (Tobin).docx: Tobin Oakhurst 1 change, 0 comments");
  expect(mainXml(file)).toContain(`<w:del w:id="`);
  expect(mainXml(file)).toContain(TOBIN);
});
