import { eveChannel } from "eve/channels/eve";
import { localDev } from "eve/channels/auth";
import { desktopToken } from "../lib/desktop-auth";

export default eveChannel({
  auth: [
    // Production (`eve start` spawned by Electron): per-launch bearer token.
    desktopToken(),
    // `eve dev` only; loopback callers. Ignored by `eve start`.
    localDev(),
  ],
});
