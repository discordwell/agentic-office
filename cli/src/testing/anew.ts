// Run before each test file: the files a worker runs share its modules, so what a module keeps for its process stands
// as at the process's start for each of them.
import { worksFor } from "@agentic-office/host/door";
import { runsAs } from "../check/apart.ts";
import { shellsAsAtStart } from "../shell-folder.ts";

shellsAsAtStart();
worksFor(null);
runsAs(null);
