/**
 * The fake's one in-memory store: the directory (tenants and accounts, shared
 * by every provider module), the deterministic id generator, and one named
 * state slot per module for its provider-specific state (calendars, grants,
 * mailboxes, channels...). The whole store dumps to JSON and loads back,
 * which is what `GET /__fake/state` and snapshot export/import build on.
 */

import { IdGenerator, type IdGeneratorState } from "./ids.ts";

/** A JSON value, as stored in dumps and free-form attributes. */
export type Json = null | boolean | number | string | Json[] | { [key: string]: Json };

export interface Tenant {
  id: string;
  /** Which provider the tenant belongs to, e.g. "google" or "microsoft". */
  provider: string;
  /** Provider-defined kind, e.g. "workspace", "consumer", "entra", "msa". */
  kind: string;
  domain: string | null;
  displayName: string | null;
  /** Provider-specific settings, interpreted by the provider's modules. */
  attributes: Record<string, Json>;
}

export interface TenantInput {
  id?: string;
  provider: string;
  kind: string;
  domain?: string | null;
  displayName?: string | null;
  attributes?: Record<string, Json>;
}

export interface Account {
  /**
   * `<provider>:<lowercased address>`; unique, and stable across runs for
   * the same seed. It follows the address, so `renameAccount` changes it:
   * never key stored module state by it. Key state by `accountRef(account)`
   * (`<provider>:<subject>`), which a rename leaves alone, and resolve it
   * back with `Directory.findByRef`.
   */
  key: string;
  provider: string;
  /** Primary address, lowercased. */
  address: string;
  /** The provider's immutable subject (Google user id, Entra object id...). */
  subject: string;
  displayName: string;
  /** Tenant id, or null for an account outside any tenant. */
  tenant: string | null;
  /** Further addresses that resolve to this account, lowercased. */
  aliases: string[];
  /** Provider-specific flags, interpreted by the provider's modules. */
  attributes: Record<string, Json>;
}

export interface AccountInput {
  provider: string;
  address: string;
  subject?: string;
  displayName?: string;
  tenant?: string | null;
  aliases?: string[];
  attributes?: Record<string, Json>;
}

/** Mints a subject for a new account of one provider. */
export type SubjectGenerator = (ids: IdGenerator, account: { provider: string; address: string; tenant: string | null }) => string;

export interface DirectoryState {
  tenants: Tenant[];
  accounts: Account[];
}

/**
 * An account's durable name, `<provider>:<subject>`. The subject is the
 * provider's immutable id, so the ref survives `renameAccount`; it is the
 * key module state about an account (mailboxes, grants, channels) uses.
 */
export function accountRef(account: Pick<Account, "provider" | "subject">): string {
  return `${account.provider}:${account.subject}`;
}

const ADDRESS = /^[^\s@]+@[^\s@]+$/;

function normaliseAddress(address: string): string {
  const lower = address.trim().toLowerCase();
  if (!ADDRESS.test(lower)) throw new Error(`not an address: ${JSON.stringify(address)}`);
  return lower;
}

function clone<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

export class Directory {
  readonly #ids: IdGenerator;
  readonly #subjectGenerators = new Map<string, SubjectGenerator>();
  #tenants = new Map<string, Tenant>();
  #accounts = new Map<string, Account>();

  constructor(ids: IdGenerator) {
    this.#ids = ids;
  }

  /**
   * Registers how a provider's subjects look. A provider module calls this
   * once at setup; accounts seeded without a subject get one from it.
   */
  setSubjectGenerator(provider: string, generator: SubjectGenerator): void {
    if (this.#subjectGenerators.has(provider)) {
      throw new Error(`a subject generator for ${provider} is already registered`);
    }
    this.#subjectGenerators.set(provider, generator);
  }

  addTenant(input: TenantInput): Tenant {
    const id = input.id ?? this.#ids.uuid("tenant");
    if (this.#tenants.has(id)) throw new Error(`tenant ${id} already exists`);
    const tenant: Tenant = {
      id,
      provider: input.provider,
      kind: input.kind,
      domain: input.domain?.toLowerCase() ?? null,
      displayName: input.displayName ?? null,
      attributes: clone(input.attributes ?? {}),
    };
    this.#tenants.set(id, tenant);
    return tenant;
  }

  getTenant(id: string): Tenant | undefined {
    return this.#tenants.get(id);
  }

  tenants(): Tenant[] {
    return [...this.#tenants.values()];
  }

  addAccount(input: AccountInput): Account {
    const provider = input.provider;
    const address = normaliseAddress(input.address);
    const aliases = (input.aliases ?? []).map(normaliseAddress);
    const tenant = input.tenant ?? null;
    if (tenant !== null) {
      const t = this.#tenants.get(tenant);
      if (!t) throw new Error(`unknown tenant ${tenant}`);
      if (t.provider !== provider) {
        throw new Error(`tenant ${tenant} belongs to provider ${t.provider}, not ${provider}`);
      }
    }
    const key = `${provider}:${address}`;
    if (this.#accounts.has(key)) throw new Error(`account ${key} already exists`);
    for (const a of [address, ...aliases]) {
      if (this.findAccount(provider, a)) throw new Error(`${provider} account ${a} already exists`);
    }
    const generator = this.#subjectGenerators.get(provider);
    const subject =
      input.subject ?? (generator ? generator(this.#ids, { provider, address, tenant }) : this.#ids.uuid(`subject:${provider}`));
    if (this.findBySubject(provider, subject)) {
      throw new Error(`${provider} subject ${subject} already exists`);
    }
    const account: Account = {
      key,
      provider,
      address,
      subject,
      displayName: input.displayName ?? address.slice(0, address.indexOf("@")),
      tenant,
      aliases,
      attributes: clone(input.attributes ?? {}),
    };
    this.#accounts.set(account.key, account);
    return account;
  }

  /**
   * Changes an account's primary address, re-keying it in place (same
   * position, subject, tenant, attributes). The key is derived from the
   * address, so this is the only safe way to change one. Refuses an address
   * another account of the provider answers to; renaming onto the account's
   * own alias drops that alias. Nothing changes on refusal.
   */
  renameAccount(key: string, newAddress: string): Account {
    const account = this.#accounts.get(key);
    if (!account) throw new Error(`unknown account ${key}`);
    const address = normaliseAddress(newAddress);
    const newKey = `${account.provider}:${address}`;
    const holder = this.findAccount(account.provider, address);
    if ((holder && holder !== account) || (newKey !== key && this.#accounts.has(newKey))) {
      throw new Error(`${account.provider} account ${address} already exists`);
    }
    const rekeyed = new Map<string, Account>();
    for (const [k, a] of this.#accounts) rekeyed.set(k === key ? newKey : k, a);
    account.key = newKey;
    account.address = address;
    account.aliases = account.aliases.filter((a) => a !== address);
    this.#accounts = rekeyed;
    return account;
  }

  getAccount(key: string): Account | undefined {
    return this.#accounts.get(key);
  }

  /** The provider's account answering to `address` (primary or alias). */
  findAccount(provider: string, address: string): Account | undefined {
    const a = address.trim().toLowerCase();
    for (const acct of this.#accounts.values()) {
      if (acct.provider === provider && (acct.address === a || acct.aliases.includes(a))) return acct;
    }
    return undefined;
  }

  /** Every provider's account answering to `address`, in insertion order. */
  findAccounts(address: string): Account[] {
    const a = address.trim().toLowerCase();
    return this.accounts().filter((acct) => acct.address === a || acct.aliases.includes(a));
  }

  findBySubject(provider: string, subject: string): Account | undefined {
    for (const acct of this.#accounts.values()) {
      if (acct.provider === provider && acct.subject === subject) return acct;
    }
    return undefined;
  }

  /** The account an `accountRef` names, or undefined. */
  findByRef(ref: string): Account | undefined {
    const colon = ref.indexOf(":");
    if (colon <= 0) return undefined;
    return this.findBySubject(ref.slice(0, colon), ref.slice(colon + 1));
  }

  accounts(): Account[] {
    return [...this.#accounts.values()];
  }

  clear(): void {
    this.#tenants.clear();
    this.#accounts.clear();
  }

  toJSON(): DirectoryState {
    return clone({ tenants: this.tenants(), accounts: this.accounts() });
  }

  load(state: DirectoryState): void {
    this.clear();
    for (const t of clone(state.tenants)) this.#tenants.set(t.id, t);
    for (const a of clone(state.accounts)) this.#accounts.set(a.key, a);
  }
}

export interface SlotDefinition<T> {
  /** The slot's empty state, used at first access and on every reset. */
  init: () => T;
  /** To JSON, when `T` isn't plain JSON already (a Map, a class). */
  serialize?: (value: T) => unknown;
  /** From JSON, the inverse of `serialize`. */
  restore?: (json: unknown) => T;
}

/** A live handle on one slot. Stays valid across reset and load. */
export interface StateHandle<T> {
  readonly key: string;
  get(): T;
  set(value: T): void;
}

export interface StoreDump {
  ids: IdGeneratorState;
  directory: DirectoryState;
  slots: Record<string, unknown>;
}

interface SlotEntry {
  def: SlotDefinition<unknown>;
  value: unknown;
  initialised: boolean;
}

export interface StoreOptions {
  /** Seed for deterministic ids. */
  seed: string;
}

export class Store {
  readonly #ids: IdGenerator;
  readonly directory: Directory;
  readonly #slots = new Map<string, SlotEntry>();
  readonly #loadListeners: (() => void)[] = [];

  constructor(options: StoreOptions) {
    this.#ids = new IdGenerator(options.seed);
    this.directory = new Directory(this.#ids);
  }

  get ids(): IdGenerator {
    return this.#ids;
  }

  /** Defines a named slot of module state. Keys are global; namespace them. */
  defineSlot<T>(key: string, def: SlotDefinition<T>): StateHandle<T> {
    if (this.#slots.has(key)) throw new Error(`state slot ${key} is already defined`);
    const entry: SlotEntry = { def: def as SlotDefinition<unknown>, value: undefined, initialised: false };
    this.#slots.set(key, entry);
    return {
      key,
      get: () => {
        if (!entry.initialised) {
          entry.value = entry.def.init();
          entry.initialised = true;
        }
        return entry.value as T;
      },
      set: (value: T) => {
        entry.value = value;
        entry.initialised = true;
      },
    };
  }

  /** The keys of every defined slot, in definition order. */
  slotKeys(): string[] {
    return [...this.#slots.keys()];
  }

  /** Empties the directory and every slot; restarts the id sequence. */
  reset(options: { seed?: string } = {}): void {
    this.#ids.reset(options.seed);
    this.directory.clear();
    for (const entry of this.#slots.values()) {
      entry.value = undefined;
      entry.initialised = false;
    }
  }

  dump(): StoreDump {
    const slots: Record<string, unknown> = {};
    for (const [key, entry] of this.#slots) {
      if (!entry.initialised) {
        entry.value = entry.def.init();
        entry.initialised = true;
      }
      const json = entry.def.serialize ? entry.def.serialize(entry.value) : entry.value;
      slots[key] = clone(json);
    }
    return { ids: this.#ids.toJSON(), directory: this.directory.toJSON(), slots };
  }

  /**
   * Replaces the whole store with a dump. Slots absent from the dump are
   * re-initialised; a slot no module defined is refused (the dump came from
   * a fake with different modules mounted).
   */
  load(dump: StoreDump): void {
    this.prepareLoad(dump)();
  }

  /**
   * A rollback: puts back a dump taken from this store a moment ago, after a
   * seed or an import failed. Every `onLoad` listener runs even when one
   * throws, and their errors are dropped: the state was live before, and the
   * caller reports the failure that caused the rollback, not the listener's.
   */
  rollback(dump: StoreDump): void {
    this.prepareLoad(dump, { tolerant: true })();
  }

  /**
   * The all-or-nothing half of `load`: checks the dump and restores every
   * slot into a staging copy, changing nothing (throws on any failure), and
   * returns the commit, which swaps everything in at once and then runs the
   * `onLoad` listeners. Lets a caller do its own work (a clock change)
   * between a load that can no longer fail and the listeners.
   */
  prepareLoad(dump: StoreDump, options: { tolerant?: boolean } = {}): () => void {
    for (const key of Object.keys(dump.slots)) {
      if (!this.#slots.has(key)) throw new Error(`unknown slot ${key} in dump`);
    }
    const ids = clone(dump.ids);
    const directory = clone(dump.directory);
    const staged = new Map<SlotEntry, unknown>();
    for (const [key, entry] of this.#slots) {
      if (Object.hasOwn(dump.slots, key)) {
        const json = clone(dump.slots[key]);
        staged.set(entry, entry.def.restore ? entry.def.restore(json) : json);
      } else {
        staged.set(entry, entry.def.init());
      }
    }
    return () => {
      this.#ids.load(ids);
      this.directory.load(directory);
      for (const [entry, value] of staged) {
        entry.value = value;
        entry.initialised = true;
      }
      for (const listener of this.#loadListeners) {
        if (!options.tolerant) {
          listener();
          continue;
        }
        try {
          listener();
        } catch {
          // A rollback: see `rollback`.
        }
      }
    };
  }

  /**
   * Runs `listener` after every `load` (a seed rollback, a snapshot import),
   * once the loaded state is in place. For state a module derives outside
   * its slots, which a load can't restore by itself.
   */
  onLoad(listener: () => void): void {
    this.#loadListeners.push(listener);
  }
}
