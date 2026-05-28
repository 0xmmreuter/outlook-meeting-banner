import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { SeenStore } from "../src/main/seen-store";

let tmp: string;

beforeEach(() => {
  tmp = mkdtempSync(join(tmpdir(), "seen-store-test-"));
});

afterEach(() => {
  rmSync(tmp, { recursive: true, force: true });
});

function clockAt(iso: string): () => Date {
  let current = new Date(iso);
  const fn = (): Date => current;
  (fn as unknown as { advance: (ms: number) => void }).advance = (ms: number) => {
    current = new Date(current.getTime() + ms);
  };
  return fn;
}

describe("SeenStore", () => {
  it("round-trips entries via save() then load()", () => {
    const path = join(tmp, "seen.json");
    const now = clockAt("2026-05-26T10:00:00.000Z");

    const writer = new SeenStore({ path, now });
    writer.getMap().set("event-1:2026-05-26T10:30:00.000Z", now().getTime());
    writer.getMap().set("event-2:2026-05-26T11:00:00.000Z", now().getTime() - 5_000);
    writer.save();

    const reader = new SeenStore({ path, now });
    reader.load();

    expect(reader.getMap().size).toBe(2);
    expect(reader.getMap().get("event-1:2026-05-26T10:30:00.000Z")).toBe(now().getTime());
    expect(reader.getMap().get("event-2:2026-05-26T11:00:00.000Z")).toBe(now().getTime() - 5_000);
  });

  it("prunes entries older than the TTL on load", () => {
    const path = join(tmp, "seen.json");
    const writeTime = new Date("2026-05-26T00:00:00.000Z").getTime();
    writeFileSync(
      path,
      JSON.stringify({
        version: 1,
        entries: [
          { key: "old-event:2026-05-25T08:00:00.000Z", seenAt: writeTime - 25 * 60 * 60 * 1000 },
          { key: "fresh-event:2026-05-26T09:00:00.000Z", seenAt: writeTime - 60_000 },
        ],
      }),
    );

    const store = new SeenStore({
      path,
      now: () => new Date(writeTime),
    });
    store.load();

    expect(store.getMap().has("old-event:2026-05-25T08:00:00.000Z")).toBe(false);
    expect(store.getMap().has("fresh-event:2026-05-26T09:00:00.000Z")).toBe(true);
  });

  it("prunes again on save() so the file stays bounded", () => {
    const path = join(tmp, "seen.json");
    const baseTime = new Date("2026-05-26T00:00:00.000Z").getTime();
    let nowMs = baseTime;
    const now = (): Date => new Date(nowMs);

    const store = new SeenStore({ path, now });
    store.getMap().set("ancient:past", baseTime - 48 * 60 * 60 * 1000);
    store.getMap().set("recent:now", baseTime);

    nowMs = baseTime + 60_000;
    store.save();

    const onDisk = JSON.parse(readFileSync(path, "utf8")) as { entries: Array<{ key: string }> };
    expect(onDisk.entries.map((e) => e.key)).toEqual(["recent:now"]);
  });

  it("bootstraps to an empty set when the file does not exist", () => {
    const path = join(tmp, "does-not-exist.json");
    const warn = vi.fn();
    const store = new SeenStore({ path, onWarn: warn });

    store.load();

    expect(store.getMap().size).toBe(0);
    expect(warn).not.toHaveBeenCalled();
  });

  it("recovers from a corrupted file by falling back to an empty set and logging a warning", () => {
    const path = join(tmp, "seen.json");
    writeFileSync(path, "{not json");

    const warn = vi.fn();
    const store = new SeenStore({ path, onWarn: warn });
    store.load();

    expect(store.getMap().size).toBe(0);
    expect(warn).toHaveBeenCalledOnce();
    expect(warn.mock.calls[0]?.[0]).toMatch(/Corrupted/);
  });

  it("recovers from an unexpected-shape file by falling back to an empty set", () => {
    const path = join(tmp, "seen.json");
    writeFileSync(path, JSON.stringify({ version: 99, entries: [] }));

    const warn = vi.fn();
    const store = new SeenStore({ path, onWarn: warn });
    store.load();

    expect(store.getMap().size).toBe(0);
    expect(warn).toHaveBeenCalledOnce();
    expect(warn.mock.calls[0]?.[0]).toMatch(/Unexpected format/);
  });

  it("creates parent directories on save()", () => {
    const path = join(tmp, "nested", "deeper", "seen.json");
    const store = new SeenStore({ path });
    store.getMap().set("e:1", Date.now());
    store.save();

    const reloaded = new SeenStore({ path });
    reloaded.load();
    expect(reloaded.getMap().has("e:1")).toBe(true);
  });
});
