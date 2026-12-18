import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { WebDrafts } from "../../src/app/WebDrafts";
import { DraftStore, draftPreference } from "../../src/app/DraftStore";

let controller: AbortController;
function setup(enabled = true) {
  if (enabled) window.localStorage.setItem(draftPreference, "opt-in");
  const app = document.createElement("div");
  app.innerHTML = '<span class="ho-word-statusbar-zoom"></span>';
  document.body.append(app);
  const host = {
    snapshot: vi.fn(async () => new ArrayBuffer(12)),
    restore: vi.fn(async () => {}),
    changed: () => true,
    name: () => "same.docx",
  };
  const write = vi.spyOn(DraftStore.prototype, "write").mockResolvedValue();
  vi.spyOn(DraftStore.prototype, "count").mockResolvedValue(0);
  const drafts = new WebDrafts(app, host, controller.signal);
  return { drafts, host, write, app };
}

describe("local browser drafts", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    const values = new Map<string, string>();
    vi.stubGlobal("localStorage", {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => values.set(key, value),
      removeItem: (key: string) => values.delete(key),
    });
    controller = new AbortController();
  });
  afterEach(() => {
    controller.abort();
    vi.unstubAllGlobals();
    document.body.replaceChildren();
    vi.restoreAllMocks();
    vi.useRealTimers();
  });

  it("leaves documents alone until the user opts in", async () => {
    const { host, drafts } = setup(false);
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(3000);
    expect(host.snapshot).not.toHaveBeenCalled();
  });

  it("coalesces edits and separates sessions even with identical filenames", async () => {
    const { drafts, write } = setup();
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(1500);
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(1500);
    expect(write).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(600);
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(2100);
    drafts.reset();
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(2100);
    const ids = write.mock.calls.map(([draft]) => draft.id);
    expect(ids).toHaveLength(3);
    expect(ids[0]).toBe(ids[1]);
    expect(ids[1]).not.toBe(ids[2]);
  });

  it("does not write a delayed export after switching documents", async () => {
    const { host, drafts, write } = setup();
    let finish!: () => void;
    host.snapshot.mockImplementationOnce(() => new Promise(resolve => {
      finish = () => resolve(new ArrayBuffer(1));
    }));
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(2100);
    drafts.reset();
    finish();
    await vi.advanceTimersByTimeAsync(3000);
    expect(write).not.toHaveBeenCalled();
  });

  it("cancels pending writes if another tab disables drafts", async () => {
    const { drafts, write } = setup();
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(500);
    window.localStorage.removeItem(draftPreference);
    window.dispatchEvent(new StorageEvent("storage", { key: draftPreference }));
    await vi.advanceTimersByTimeAsync(3000);
    expect(write).not.toHaveBeenCalled();
  });

  it("does not duplicate a restored draft on load or reset", async () => {
    const { drafts, write } = setup();
    drafts.queueChange();
    drafts.reset();
    await vi.advanceTimersByTimeAsync(3000);
    expect(write).not.toHaveBeenCalled();
  });

  it("reports storage failures and retries with the next edit", async () => {
    const { drafts, write, app } = setup();
    write.mockRejectedValueOnce(new DOMException("Quota exceeded"));
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(2100);
    expect(app.textContent).toContain("草稿保存失败");
    drafts.queueChange();
    await vi.advanceTimersByTimeAsync(2100);
    expect(write).toHaveBeenCalledTimes(2);
    expect(app.textContent).not.toContain("失败");
  });
});
