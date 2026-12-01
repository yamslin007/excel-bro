import { webcrypto } from 'node:crypto';
import { vi } from 'vitest';

export function installReviewBeforeTestDb() {
  const records = new Map<string, unknown>();
  vi.stubGlobal('crypto', webcrypto);
  vi.stubGlobal('indexedDB', {
    open() {
      const request: any = {};
      queueMicrotask(() => {
        request.result = {
          close() {},
          transaction() {
            const tx: any = {};
            tx.objectStore = () => {
              const action = (kind: 'add' | 'put' | 'get' | 'delete', key: string, value?: unknown) => {
                const result: any = {};
                queueMicrotask(() => {
                  if (kind === 'add' && records.has(key)) {
                    tx.onabort?.();
                    return;
                  }
                  if (kind === 'add' || kind === 'put') records.set(key, structuredClone(value));
                  if (kind === 'delete') records.delete(key);
                  result.result = kind === 'get' ? structuredClone(records.get(key)) : key;
                  tx.oncomplete?.();
                });
                return result;
              };
              return {
                get: (key: string) => action('get', key),
                add: (value: unknown, key: string) => action('add', key, value),
                put: (value: unknown, key: string) => action('put', key, value),
                delete: (key: string) => action('delete', key)
              };
            };
            return tx;
          }
        };
        request.onsuccess?.();
      });
      return request;
    }
  });
  return records;
}
