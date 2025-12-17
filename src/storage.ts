/* eslint-disable @typescript-eslint/no-explicit-any */

// Your spec: use window.storage.set/get. We support both sync and async implementations.
// We also keep an in-memory fallback if window.storage is not provided by the host.

type MaybePromise<T> = T | Promise<T>;

type WindowStorageAPI = {
  get?: (key: string) => MaybePromise<string | null | undefined>;
  set?: (key: string, value: string) => MaybePromise<void>;
  remove?: (key: string) => MaybePromise<void>;
};

const mem = new Map<string, string>();

function api(): WindowStorageAPI | null {
  const w = window as any;
  const s = w?.storage as WindowStorageAPI | undefined;
  if (s?.get && s?.set) return s;
  return null;
}

async function toPromise<T>(v: MaybePromise<T>): Promise<T> {
  return v instanceof Promise ? await v : v;
}

export async function storageGet(key: string): Promise<string | null> {
  const s = api();
  if (!s) {
    // fallback
    return mem.has(key) ? mem.get(key)! : null;
  }
  const v = await toPromise(s.get!(key));
  if (v === undefined) return null;
  return v ?? null;
}

export async function storageSet(key: string, value: string): Promise<void> {
  const s = api();
  if (!s) {
    mem.set(key, value);
    return;
  }
  await toPromise(s.set!(key, value));
}

export async function storageRemove(key: string): Promise<void> {
  const s = api();
  if (!s) {
    mem.delete(key);
    return;
  }
  if (s.remove) await toPromise(s.remove(key));
  else await toPromise(s.set!(key, "")); // degrade gracefully if remove isn't available
}

// Simple index helpers so we can "list keys" without needing storage.enumerate()
export async function indexAdd(indexKey: string, itemKey: string): Promise<void> {
  const raw = await storageGet(indexKey);
  const arr: string[] = raw ? JSON.parse(raw) : [];
  if (!arr.includes(itemKey)) arr.unshift(itemKey);
  await storageSet(indexKey, JSON.stringify(arr));
}

export async function indexRemove(indexKey: string, itemKey: string): Promise<void> {
  const raw = await storageGet(indexKey);
  const arr: string[] = raw ? JSON.parse(raw) : [];
  const next = arr.filter((k) => k !== itemKey);
  await storageSet(indexKey, JSON.stringify(next));
}

export async function indexList(indexKey: string): Promise<string[]> {
  const raw = await storageGet(indexKey);
  return raw ? (JSON.parse(raw) as string[]) : [];
}

