export interface Draft {
  id: string;
  name: string;
  time: number;
  file: Blob;
}

// Different editors can share an origin (for example on GitHub Pages).
const scope = "owloffice-word-drafts:" + (globalThis.location?.pathname ?? "/").replace(/index\.html$/, "");
export const draftPreference = scope + ":enabled";

export class DraftStore {
  private async run<T>(mode: IDBTransactionMode, action: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      const request = indexedDB.open(scope, 1);
      request.onupgradeneeded = () => request.result.createObjectStore("copies", { keyPath: "id" });
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      return await new Promise<T>((resolve, reject) => {
        const transaction = db.transaction("copies", mode);
        const request = action(transaction.objectStore("copies"));
        transaction.oncomplete = () => resolve(request.result);
        transaction.onabort = () => reject(transaction.error);
      });
    } finally {
      db.close();
    }
  }

  count(): Promise<number> {
    return this.run("readonly", store => store.count());
  }

  async list(): Promise<Draft[]> {
    const rows: Draft[] = await this.run("readonly", store => store.getAll());
    return rows.sort((a, b) => b.time - a.time);
  }

  async write(draft: Draft, token: string): Promise<void> {
    await this.run("readwrite", store => {
      // Turning off drafts invalidates work queued by any tab before the change.
      if (window.localStorage.getItem(draftPreference) !== token) throw new Error("Draft setting changed");
      return store.put(draft);
    });
  }

  async remove(id?: string): Promise<void> {
    await this.run("readwrite", store => id === undefined ? store.clear() : store.delete(id));
  }
}
