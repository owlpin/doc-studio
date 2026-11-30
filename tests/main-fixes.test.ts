import { chmod, readFile, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { makeSampleDocx, tmpDir } from "./helpers";

const dir = await tmpDir();
const subsDir = path.join(dir, "state");
process.env.DOC_STUDIO_SUBSCRIPTIONS = path.join(subsDir, "subscriptions.json");
process.env.DOC_STUDIO_OWLPIN_API = "https://owlpin.test/";
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { loadSubscriptions, readSubscriptions, updateSubscriptions, writeSubscriptions } = await import("../agent/lib/subscriptions/store");
const account = await import("../electron/owlpin-account");
const { DocumentStore } = await import("../agent/lib/document-store");
const { ExternalEditor } = await import("../electron/external-edit");
type ExternalImport = import("../electron/external-edit").ExternalImport;

const SUBS = process.env.DOC_STUDIO_SUBSCRIPTIONS!;
const HOUR = 60 * 60 * 1000;
const realFetch = globalThis.fetch;
afterEach(async () => {
  globalThis.fetch = realFetch;
  await chmod(subsDir, 0o700).catch(() => {});
});

describe("subscriptions store", () => {
  const file = path.join(dir, "subs-a.json");

  it("a missing file is empty, and an update creates it", () => {
    expect(loadSubscriptions(file)).toEqual({ model: {}, auth: {} });
    updateSubscriptions((s) => {
      s.active = "workbuddy";
    }, file);
    expect(readSubscriptions(file).active).toBe("workbuddy");
  });

  it("an unreadable file is never overwritten by an update", async () => {
    writeSubscriptions({ model: {}, auth: { workbuddy: { type: "oauth", access: "a" } } }, file);
    expect(readSubscriptions(file).auth.workbuddy?.access).toBe("a");
    await writeFile(file, '{"model": {}, "auth": {"workbuddy"'); // half-written / corrupt
    expect(() =>
      updateSubscriptions((s) => {
        s.active = "workbuddy";
      }, file),
    ).toThrow();
    expect(await readFile(file, "utf8")).toBe('{"model": {}, "auth": {"workbuddy"');
    // Readers keep the last good version meanwhile.
    expect(readSubscriptions(file).auth.workbuddy?.access).toBe("a");
  });

  it("an update that changes nothing doesn't write", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "qwenwork" }, file);
    const before = await stat(file);
    await new Promise((r) => setTimeout(r, 20));
    updateSubscriptions((s) => {
      if (s.active !== "qwenwork") s.active = "qwenwork";
    }, file);
    const after = await stat(file);
    expect(after.ino).toBe(before.ino);
    expect(after.mtimeMs).toBe(before.mtimeMs);
  });
});

type Call = { url: string; body: Record<string, string> };
function mockFetch(handler: (c: Call) => Response) {
  const calls: Call[] = [];
  globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const c = { url: String(input), body: init?.body ? Object.fromEntries(new URLSearchParams(String(init.body))) : {} };
    calls.push(c);
    return handler(c);
  }) as typeof fetch;
  return calls;
}
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
const owlpin = (refresh: string, expires: number) => ({ access: `at-${refresh}`, refresh, expires, user: { id: "7", email: "a@b.cn" } });

describe("Owlpin refresh", () => {
  beforeEach(() => writeSubscriptions({ model: {}, auth: {} }));

  it("keeps rotated tokens in memory when they can't be saved, and saves them later", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "owlpin", owlpin: owlpin("rt-1", Date.now() + 60_000) });
    let n = 1;
    const calls = mockFetch(() => (n++, json({ access_token: `at-${n}`, refresh_token: `rt-${n}`, expires_in: 3600 })));
    await chmod(subsDir, 0o500); // the file can be read but not replaced
    expect(await account.refreshIfNeeded()).toBe("renewed");
    expect(readSubscriptions().owlpin?.refresh).toBe("rt-1");
    // The next refresh uses the new token, not the spent one on disk.
    expect(await account.refreshIfNeeded({ force: true })).toBe("renewed");
    expect(calls.map((c) => c.body.refresh_token)).toEqual(["rt-1", "rt-2"]);
    await chmod(subsDir, 0o700);
    expect(await account.refreshIfNeeded({ force: true })).toBe("renewed");
    expect(calls.map((c) => c.body.refresh_token)).toEqual(["rt-1", "rt-2", "rt-3"]);
    expect(readSubscriptions().owlpin).toMatchObject({ refresh: "rt-4", access: "at-4" });
  }, 20_000);

  it("a forced refresh that joins one with nothing to do runs its own", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "owlpin", owlpin: owlpin("rt-a", Date.now() + HOUR) });
    const calls = mockFetch(() => json({ access_token: "at-b", refresh_token: "rt-b", expires_in: 3600 }));
    const plain = account.refreshIfNeeded();
    const forced = account.refreshIfNeeded({ force: true });
    expect(await plain).toBe("none");
    expect(await forced).toBe("renewed");
    expect(calls).toHaveLength(1);
    expect(readSubscriptions().owlpin?.refresh).toBe("rt-b");
  });
});

describe("document store", () => {
  it("concurrent replaceFile calls in one process don't share a temp file", async () => {
    const store = new DocumentStore();
    const src = path.join(dir, "并发.docx");
    await makeSampleDocx(src);
    const meta = await store.importFile(src);
    const sources = await Promise.all(
      Array.from({ length: 12 }, async (_, i) => {
        const f = path.join(dir, `v${i}.docx`);
        await writeFile(f, Buffer.alloc(1000 + i, i));
        return f;
      }),
    );
    await expect(Promise.all(sources.map((f) => store.replaceFile(meta.id, f)))).resolves.toHaveLength(12);
  });
});

describe("external edit sessions", () => {
  function editor(store: InstanceType<typeof DocumentStore>, events: ExternalImport[], settleMs = 20) {
    return new ExternalEditor({
      store,
      render: async () => {
        throw new Error("no drafts here");
      },
      draftVersion: async () => null,
      validate: async () => {},
      openPath: async () => "",
      onImported: (e) => events.push(e),
      timing: { debounceMs: 40, settleMs, retries: 0 },
    });
  }

  it("each new copy gets its own folder, and an old copy that can't be removed doesn't block", async () => {
    const store = new DocumentStore();
    const src = path.join(dir, "锁定.docx");
    await makeSampleDocx(src);
    const meta = await store.importFile(src);
    const ed = editor(store, []);
    const a = await (ed as any).start(meta, null);
    const b = await (ed as any).start(meta, null);
    expect(path.dirname(b.copyPath)).not.toBe(path.dirname(a.copyPath));
    expect((await stat(b.copyPath)).isFile()).toBe(true);
    await expect(stat(a.copyPath)).rejects.toThrow();
    await ed.forget(meta.id);
    ed.close();
  });

  it("a check still running for a replaced session imports nothing", async () => {
    const store = new DocumentStore();
    const src = path.join(dir, "旧会话.docx");
    await makeSampleDocx(src);
    const meta = await store.importFile(src);
    const events: ExternalImport[] = [];
    const ed = editor(store, events, 300);
    const old = await (ed as any).start(meta, null);
    (ed as any).stop(old);
    await writeFile(old.copyPath, Buffer.concat([await readFile(old.copyPath), Buffer.from("edit")]));
    const checking = (ed as any).check(old) as Promise<void>;
    await new Promise((r) => setTimeout(r, 50)); // inside the settle wait
    const fresh = await (ed as any).start(meta, null);
    await checking;
    await new Promise((r) => setTimeout(r, 400));
    await ed.idle();
    expect(events).toHaveLength(0);
    expect((ed as any).sessions.get(meta.id)).toBe(fresh);
    await ed.forget(meta.id);
    ed.close();
  });
});
