// The walk behind each index that a browser bundle imports: every module its value imports reach, through its
// package and the workspace packages it names, stays inside SAFE. Types are stripped as the build strips them
// (verbatimModuleSyntax), so `import { type A } from "x"` still loads x.
import { readFileSync } from "node:fs";
import { createRequire, stripTypeScriptTypes } from "node:module";
import { dirname, resolve } from "node:path";

/** Packages a browser may load, each with why. A workspace package here is walked in turn. */
export const SAFE: Readonly<Record<string, string>> = {
  zod: "schemas only; no Node built-in",
  "@agentic-office/ids": "id schemas and branded types",
};

/** The `*-types` packages hold declarations and schemas, so they are safe by name; their own imports are walked too. */
const safe = (specifier: string): boolean =>
  specifier in SAFE ||
  packageOf(specifier) in SAFE ||
  /^@agentic-office\/[a-z0-9-]+-types$/.test(packageOf(specifier));

const SPECIFIER =
  /(?:^|[\s;}])(?:import|export)\s*(?:[^"';]*?\sfrom\s*)?["']([^"']+)["']|\bimport\s*\(\s*["']([^"']+)["']\s*\)/g;

const packageOf = (specifier: string): string =>
  specifier
    .split("/")
    .slice(0, specifier.startsWith("@") ? 2 : 1)
    .join("/");

/** Each value import the module at `file` makes, after its types are stripped. */
function valueImports(file: string): readonly string[] {
  const code = stripTypeScriptTypes(readFileSync(file, "utf8"));
  return [...code.matchAll(SPECIFIER)].map((match) => (match[1] ?? match[2])!);
}

/** Every package the entry's value imports reach, as "<package> (from <file>)" for each one outside SAFE. */
export function unsafeReached(entry: string): readonly string[] {
  const seen = new Set<string>();
  const unsafe: string[] = [];
  const walk = (file: string): void => {
    if (seen.has(file)) return;
    seen.add(file);
    for (const specifier of valueImports(file)) {
      if (specifier.startsWith(".")) {
        walk(resolve(dirname(file), specifier));
        continue;
      }
      if (!safe(specifier)) {
        unsafe.push(
          `${specifier} (from ${file.replace(/^.*?\/(features|platform|packages)\//, "$1/")})`,
        );
        continue;
      }
      const target = createRequire(file).resolve(specifier);
      if (!target.includes("/node_modules/") && /\.tsx?$/.test(target)) walk(target);
    }
  };
  walk(entry);
  return [...new Set(unsafe)].sort();
}
