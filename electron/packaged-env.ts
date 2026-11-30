// Imported first by main.ts, before anything reads the environment: an installed app ignores the dev/test
// overrides (DOC_STUDIO_DEV_URL, DOC_STUDIO_WORKSPACE, DOC_STUDIO_HOME, DOC_STUDIO_SUBSCRIPTIONS,
// DOC_STUDIO_OWLPIN_API, DOC_STUDIO_SMOKE, …), so a variable set in the user's environment can't point it
// at another server, data directory or page. agent/lib reads them in this process and in the eve server,
// which inherits this process's environment.
import { app } from "electron";
import { isDevOverride } from "./security-policy";

if (app.isPackaged) {
  for (const name of Object.keys(process.env)) if (isDevOverride(name)) delete process.env[name];
}
