import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname } from "node:path";

const DEFAULT_TTL_MS = 24 * 60 * 60 * 1000;
const FILE_VERSION = 1;

export interface SeenStoreOptions {
  path: string;
  ttlMs?: number;
  now?: () => Date;
  onWarn?: (message: string, detail: unknown) => void;
}

interface PersistedEntry {
  key: string;
  seenAt: number;
}

interface PersistedFile {
  version: typeof FILE_VERSION;
  entries: PersistedEntry[];
}

function isPersistedEntry(value: unknown): value is PersistedEntry {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const candidate = value as { key?: unknown; seenAt?: unknown };
  return (
    typeof candidate.key === "string" &&
    typeof candidate.seenAt === "number" &&
    Number.isFinite(candidate.seenAt)
  );
}

function isPersistedFile(value: unknown): value is PersistedFile {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const candidate = value as { version?: unknown; entries?: unknown };
  if (candidate.version !== FILE_VERSION) {
    return false;
  }
  if (!Array.isArray(candidate.entries)) {
    return false;
  }
  return candidate.entries.every(isPersistedEntry);
}

/**
 * Persistent dedupe store for "we already showed the banner for this meeting"
 * keys. Backed by a small JSON file. Atomic writes via write-to-temp + rename
 * so a `kill -9` mid-write cannot leave a half-written file behind.
 *
 * Path and clock are injected so this module is unit-testable without
 * depending on `electron`.
 */
export class SeenStore {
  private readonly path: string;
  private readonly ttlMs: number;
  private readonly now: () => Date;
  private readonly onWarn: (message: string, detail: unknown) => void;
  private readonly seen = new Map<string, number>();

  constructor(opts: SeenStoreOptions) {
    this.path = opts.path;
    this.ttlMs = opts.ttlMs ?? DEFAULT_TTL_MS;
    this.now = opts.now ?? (() => new Date());
    this.onWarn = opts.onWarn ?? (() => undefined);
  }

  /**
   * Load the persisted set from disk, prune expired entries, and replace any
   * in-memory state. Missing or corrupted files are treated as "no entries"
   * with a warning so a bad file never blocks the app from starting.
   */
  load(): void {
    this.seen.clear();

    if (!existsSync(this.path)) {
      return;
    }

    let raw: string;
    try {
      raw = readFileSync(this.path, "utf8");
    } catch (error) {
      this.onWarn(`Failed to read ${this.path}; starting with an empty set.`, error);
      return;
    }

    let parsed: unknown;
    try {
      parsed = JSON.parse(raw);
    } catch (error) {
      this.onWarn(`Corrupted ${this.path}; starting with an empty set.`, error);
      return;
    }

    if (!isPersistedFile(parsed)) {
      this.onWarn(`Unexpected format in ${this.path}; starting with an empty set.`, parsed);
      return;
    }

    for (const entry of parsed.entries) {
      this.seen.set(entry.key, entry.seenAt);
    }
    this.prune();
  }

  /**
   * Persist the current state atomically. Pruning runs first so the file
   * stays bounded.
   */
  save(): void {
    this.prune();

    const payload: PersistedFile = {
      version: FILE_VERSION,
      entries: Array.from(this.seen, ([key, seenAt]) => ({ key, seenAt })),
    };

    try {
      mkdirSync(dirname(this.path), { recursive: true });
    } catch (error) {
      this.onWarn(`Failed to ensure directory for ${this.path}.`, error);
      return;
    }

    const tmp = `${this.path}.tmp.${process.pid}.${this.now().getTime()}`;
    try {
      writeFileSync(tmp, JSON.stringify(payload), { encoding: "utf8" });
      renameSync(tmp, this.path);
    } catch (error) {
      this.onWarn(`Failed to persist ${this.path}.`, error);
    }
  }

  prune(): void {
    const threshold = this.now().getTime() - this.ttlMs;
    for (const [key, seenAt] of this.seen) {
      if (seenAt < threshold) {
        this.seen.delete(key);
      }
    }
  }

  /**
   * Returns the backing Map so callers (e.g. `selectDueMeeting`) can read and
   * mutate it directly. Callers must invoke `save()` afterwards to persist.
   */
  getMap(): Map<string, number> {
    return this.seen;
  }
}
