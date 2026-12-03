import { describe, expect, it } from "vitest";
import { pickDmg } from "../electron/update-files";

const f = (url: string) => ({ url });

describe("pickDmg", () => {
  const perChip = [f("Doc Studio-0.2.0-mac-x64.zip"), f("Doc Studio-0.2.0-mac-x64.dmg"), f("Doc Studio-0.2.0-mac-arm64.zip"), f("Doc Studio-0.2.0-mac-arm64.dmg")];

  it("picks the dmg for the chip, whatever the order", () => {
    expect(pickDmg(perChip, "arm64")?.url).toBe("Doc Studio-0.2.0-mac-arm64.dmg");
    expect(pickDmg(perChip, "x64")?.url).toBe("Doc Studio-0.2.0-mac-x64.dmg");
  });

  it("a feed with only zips (dmgs aren't listed in it): the dmg beside the chip's zip", () => {
    const zips = [f("Doc Studio-0.1.7-mac-x64.zip"), f("Doc Studio-0.1.7-mac-arm64.zip")];
    expect(pickDmg(zips, "arm64")?.url).toBe("Doc Studio-0.1.7-mac-arm64.dmg");
    expect(pickDmg(zips, "x64")?.url).toBe("Doc Studio-0.1.7-mac-x64.dmg");
  });

  it("falls back to the first file", () => {
    expect(pickDmg([f("a.zip")], "arm64")?.url).toBe("a.zip");
    expect(pickDmg([], "arm64")).toBeUndefined();
  });
});
