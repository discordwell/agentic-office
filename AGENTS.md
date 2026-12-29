# Agentic Office

- **ao does what is done to a document:** reading, changing, joining, comparing, checking and drawing Word files, workbooks, decks and PDFs, in a file and, where a call for it exists, in the program that has the file open.
- **A program that hosts ao has the rest:** who may open a file, its versions, a person's approval, the conversation and the windows. None of that is built here. Where a host lacks something that is done to a document, it is built here, and not beside ao in the host.
- **One way to change a file.** Every change of a file, by the command, the plugin or `agentic-office/calls`, goes through one way of writing it. What makes a new file, `ao new`, `ao join` and a PDF turned into Word or a workbook, writes beside the sessions. A new caller gets a call, never a second path.
- **What no caller and no measured result needs, goes.** A line of ours that is wrong about right work is taken away first.
- **A receipt says only what was looked at.** What changed in a Word file, a workbook's cells or a slide's units and was not asked for is a refusal. Where ao cannot prove a part unchanged, as a deck's theme or a page of a PDF, the receipt leaves it out of what it calls unchanged.
- Before a push: `pnpm typecheck`, and the tests of what you touched.

## Tests, in four places

- **Always**, on every change, under a minute: `pnpm test:always` runs `*.always.test.ts`. Each kind of file is opened, changed and saved with nothing lost, the calls keep their shape, and what once harmed a person's file does not come back.
- **With its part**, by whoever edits it: `pnpm exec vitest related --run <the files you changed>`. Each rule once, beside its code, through the part's own door, on data in memory. Through the command there is only what the command itself does. `pnpm test` runs all of them.
- **Now and then**, before a release: `pnpm run harness`, for what LibreOffice draws (`*.harness.ts`) and for tests of time (`*.time.harness.ts`), which run there alone.
- **Not kept:** what only showed that a change works. It ran once, and its result is in the commit.
- A new test needs a fault that a person met, or a promise to a caller. A slip that an agent made up gets a mend and no test.
