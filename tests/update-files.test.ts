import { describe, expect, it } from "vitest";
import { pickDmg } from "../electron/update-files";

const f = (url: string) => ({ url });

describe("pickDmg", () => {
  const perChip = [f("Doc Studio-0.2.0-mac-x64.zip"), f("Doc Studio-0.2.0-mac-x64.dmg"), f("Doc Studio-0.2.0-mac-arm64.zip"), f("Doc Studio-0.2.0-mac-arm64.dmg")];

  it("picks the dmg for the chip, whatever the order", () => {
    expect(pickDmg(perChip, "arm64")?.url).toBe("Doc Studio-0.2.0-mac-arm64.dmg");
    expect(pickDmg(perChip, "x64")?.url).toBe("Doc Studio-0.2.0-mac-x64.dmg");
  });

  it("falls back to a universal dmg, then the first file", () => {
    const universal = [f("Doc Studio-0.1.1-universal-mac.zip"), f("Doc Studio-0.1.1-universal.dmg")];
    expect(pickDmg(universal, "x64")?.url).toBe("Doc Studio-0.1.1-universal.dmg");
    expect(pickDmg([f("a.zip")], "arm64")?.url).toBe("a.zip");
    expect(pickDmg([], "arm64")).toBeUndefined();
  });
});
