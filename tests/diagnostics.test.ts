import { describe, expect, it } from "vitest";
import { feedbackUrl } from "../electron/links";
import { formatLine, MAX_LINE, redact } from "../electron/redact";

describe("log redaction", () => {
  it("masks bearer tokens, token fields, API keys and emails", () => {
    expect(redact("Authorization: Bearer eyJhbGciOi.abc.def")).toBe("Authorization: Bearer ***");
    expect(redact('{"access_token":"at_123456789","refresh_token":"rt_987654321"}')).toBe('{"access_token":"***","refresh_token":"***"}');
    expect(redact("POST /oauth/token code_verifier=abcdEFGH1234&x=1")).toBe("POST /oauth/token code_verifier=***&x=1");
    expect(redact("apiKey: sk-ant-api03-abcdefghijkl")).not.toContain("abcdefghijkl");
    expect(redact("key sk-proj-ABCDEFGHIJKL failed")).toBe("key sk-*** failed");
    expect(redact("signed in as alice.wong@example.com")).toBe("signed in as a***@example.com");
  });

  it("leaves ordinary messages alone", () => {
    const line = "[doc-studio] eve server exited unexpectedly (code 1) at /Users/x/Library/Application Support";
    expect(redact(line)).toBe(line);
  });

  it("formats one line with time, source and level, indenting continuation lines and cutting long ones", () => {
    const now = new Date("2026-12-04T08:00:00.000Z");
    expect(formatLine("main", "error", "boom\n  at f (a.js:1)", now)).toBe("2026-12-04T08:00:00.000Z [main] ERROR boom\n      at f (a.js:1)\n");
    const long = formatLine("eve", "info", "x".repeat(MAX_LINE + 50), now);
    expect(long).toContain("…(50 more chars)");
    expect(long.length).toBeLessThan(MAX_LINE + 100);
  });
});

describe("feedbackUrl", () => {
  it("fills in the version and system as 金数据 x_field_1", () => {
    const url = new URL(feedbackUrl("0.1.9", "macOS 15.1 arm64"));
    expect(url.origin + url.pathname).toBe("https://mjparfoz.jsjform.com/f/TYYjvn");
    expect(url.searchParams.get("x_field_1")).toBe("Doc Studio 0.1.9 · macOS 15.1 arm64");
  });
});
