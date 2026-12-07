import initialize, { Layout, layout_interface_version } from "./wasm/word_clone.js";

type Version = { sessionId: number; version: number };
type Request =
  | { type: "initialize" }
  | ({ type: "reset"; pageHeight: number } & Version)
  | ({ type: "appendMeasurements"; items: Uint32Array; final: boolean } & Version)
  | ({ type: "applyChanges"; baseVersion: number; ranges: Uint32Array; items: Uint32Array } & Version)
  | ({ type: "cancel" | "accept" } & Version);

type Job = Version & { baseVersion: number | null; scheduled: boolean; done: boolean };
type DocumentLayout = { id: number; height: number; engine: Layout; accepted: number; job?: Job };
let initialized = false;
let current: DocumentLayout | undefined;

function publishError(error: unknown, version?: Version) {
  self.postMessage({
    type: "error", sessionId: version?.sessionId, version: version?.version,
    message: error instanceof Error ? error.message : String(error),
  });
}

function schedule(doc: DocumentLayout, job: Job) {
  if (job.scheduled || job.done) return;
  job.scheduled = true;
  setTimeout(() => {
    if (current !== doc || doc.job !== job) return;
    job.scheduled = false;
    try {
      const result = doc.engine.step(10, 256);
      const status = result[0];
      job.done = status === 2;
      const address = { sessionId: job.sessionId, version: job.version };

      if (job.baseVersion === null && (result.length > 1 || job.done)) {
        const bounds = result.subarray(1);
        self.postMessage({ type: "pages", ...address, bounds, done: job.done }, [bounds.buffer]);
      } else if (job.baseVersion !== null && job.done) {
        const patch = doc.engine.page_patch();
        const bounds = patch.subarray(2);
        self.postMessage({
          type: "pages", ...address, baseVersion: job.baseVersion,
          start: patch[0], removed: patch[1], bounds, done: true,
        }, [bounds.buffer]);
      }
      if (status === 0) schedule(doc, job);
    } catch (error) {
      doc.engine.cancel();
      doc.job = undefined;
      publishError(error, job);
    }
  }, 0);
}

function newJob(request: Version, baseVersion: number | null): Job {
  return { sessionId: request.sessionId, version: request.version, baseVersion, scheduled: false, done: false };
}

self.addEventListener("message", async ({ data }: MessageEvent<Request>) => {
  try {
    if (data.type === "initialize") {
      await initialize();
      initialized = true;
      self.postMessage({ type: "ready", version: layout_interface_version() });
      return;
    }
    if (!initialized) return;
    if (data.type === "reset") {
      if (current?.id !== data.sessionId || current.height !== data.pageHeight) {
        current?.engine.free();
        current = { id: data.sessionId, height: data.pageHeight, engine: new Layout(data.pageHeight), accepted: 0 };
      }
      current.engine.reset();
      current.job = newJob(data, null);
      return;
    }

    const doc = current;
    if (doc?.id !== data.sessionId) return;
    if (data.type === "applyChanges") {
      if (doc.accepted !== data.baseVersion || doc.accepted === 0) {
        self.postMessage({ type: "baseMismatch", sessionId: data.sessionId, version: data.version });
        return;
      }
      if (!doc.engine.apply_changes(data.ranges, data.items)) throw new Error("Invalid measurement changes.");
      doc.job = newJob(data, data.baseVersion);
      schedule(doc, doc.job);
      return;
    }
    if (doc.job?.version !== data.version) return;
    if (data.type === "cancel") {
      doc.engine.cancel();
      doc.job = undefined;
    } else if (data.type === "accept") {
      if (!doc.engine.accept()) throw new Error("Cannot accept an unfinished calculation.");
      doc.accepted = data.version;
      doc.job = undefined;
    } else if (data.type === "appendMeasurements") {
      if (!doc.engine.append_measurements(data.items, data.final)) throw new Error("Invalid measured items.");
      schedule(doc, doc.job);
    }
  } catch (error) {
    publishError(error, "sessionId" in data ? data : undefined);
  }
});
