// LibreOffice's answers kept in the document's state folder, so a look after a save, or after a look that ran out of
// time while it drew, goes on from the finished conversion of the same bytes. They go when the folder does. Another
// LibreOffice or a font put on the machine draws another page, so a conversion is known by the program and the fonts'
// folders too.
import { createHash } from "node:crypto";
import { existsSync, readdirSync, readFileSync, rmSync, statSync, utimesSync } from "node:fs";
import { extname, join } from "node:path";
import type { ConvertRequest, ConvertTransport } from "@agentic-office/service/render";
import { writeAtomic, type Paths } from "@agentic-office/host/state";

/** The conversions kept of one document: of the file as it is and was, and of the copies its pages are read from. */
const MOST = 6;
const PDF = "application/pdf";

const FONTS = [
  "/usr/share/fonts",
  "/usr/local/share/fonts",
  "/Library/Fonts",
  ...[".fonts", ".local/share/fonts", "Library/Fonts"].map((dir) => join(process.env["HOME"] ?? "/", dir)),
];

/** The program, and when it and each folder of fonts last changed. */
export const drawnWith = (program: string | null): string =>
  [
    ...(program === null ? [] : [program]),
    ...FONTS.filter((dir) => existsSync(dir)).flatMap((dir) => [
      dir,
      ...readdirSync(dir, { withFileTypes: true }).flatMap((d) => (d.isDirectory() ? [join(dir, d.name)] : [])),
    ]),
  ]
    .map((path) => `${path} ${statSync(path, { throwIfNoEntry: false })?.mtimeMs ?? 0}`)
    .join("\n");

function nameOf(request: ConvertRequest, program: string | null): string {
  const hash = createHash("sha256").update(`${request.path}\n${drawnWith(program)}\n`);
  for (const f of request.form)
    if ("file" in f) hash.update(extname(f.file.name).toLowerCase()).update(f.file.bytes);
    else hash.update(`\n${f.name}=${f.value}\n`);
  return `${hash.digest("hex").slice(0, 32)}.pdf`;
}

function pruned(dir: string): void {
  const age = (name: string): number => statSync(join(dir, name), { throwIfNoEntry: false })?.mtimeMs ?? 0;
  const old = readdirSync(dir).sort((a, b) => age(b) - age(a)).slice(MOST);
  for (const name of old) rmSync(join(dir, name), { force: true });
}

/**
 * The converter of one document's bytes, `program` (null: the host's own), which answers from what it kept while the
 * document's folder is there.
 */
export function keptConversions(
  transport: ConvertTransport,
  p: Paths,
  program: string | null,
): ConvertTransport {
  const dir = join(p.state, "converted");
  return {
    async send(request) {
      if (!existsSync(p.host)) return transport.send(request);
      const path = join(dir, nameOf(request, program));
      if (existsSync(path)) {
        utimesSync(path, new Date(), new Date());
        return { status: 200, contentType: PDF, bytes: new Uint8Array(readFileSync(path)) };
      }
      const answer = await transport.send(request);
      if ("status" in answer && answer.status === 200 && answer.contentType === PDF && existsSync(p.host)) {
        writeAtomic(path, answer.bytes);
        pruned(dir);
      }
      return answer;
    },
  };
}
