// Keeps the journal in one file in a folder: Google Drive (drive.js) or memory (practice mode).
//   journal.json   everything
//   backups/       one copy per day it changed, plus one before each restore
import { UserError, cleanJournal, emptyJournal, localDate } from './journal.js';

const FILE = 'journal.json';
const DAILY = /^journal-\d{4}-\d{2}-\d{2}\.json$/;
const BACKUPS_TO_KEEP = 60;

async function readText(folder, name) {
  try {
    return await (await (await folder.getFileHandle(name)).getFile()).text();
  } catch (error) {
    if (error.name === 'NotFoundError') return null;
    throw error;
  }
}
async function writeText(folder, name, text) {
  const out = await (await folder.getFileHandle(name, { create: true })).createWritable();
  await out.write(text);
  await out.close();
}
function parse(text) {
  let raw;
  try { raw = JSON.parse(text); } catch { throw new UserError('The journal file in Google Drive is damaged. Restore a copy from its backups folder.'); }
  return cleanJournal(raw);
}

export class JournalFile {
  #folder;
  #seen = false;
  #queue = Promise.resolve();

  constructor(folder) { this.#folder = folder; }

  /** The saved journal, or null if there isn't one yet. */
  async load() {
    const text = await this.#read();
    return text == null ? null : parse(text);
  }

  /** Reads the newest copy, changes it, and saves it. Changes run one at a time. */
  update(makeNext) {
    return this.#inTurn(async () => {
      const text = await this.#read();
      const next = makeNext(text == null ? emptyJournal() : parse(text));
      if (text != null) await this.#backUp(text, `journal-${localDate()}.json`);
      return this.#write(next);
    });
  }

  /** Replaces everything, after setting the current copy aside. */
  replace(journal) {
    return this.#inTurn(async () => {
      const text = await this.#read();
      if (text != null) await this.#backUp(text, `before-restore-${new Date().toISOString().replace(/[:.]/g, '-')}.json`);
      return this.#write(cleanJournal(journal));
    });
  }

  #inTurn(work) {
    const result = this.#queue.then(work);
    this.#queue = result.catch(() => {});
    return result;
  }

  async #read() {
    const text = await readText(this.#folder, FILE);
    if (text == null && this.#seen) throw new UserError('The journal file is missing from Google Drive. Check the Drive trash. Nothing was saved.');
    this.#seen ||= text != null;
    return text;
  }

  async #write(journal) {
    await writeText(this.#folder, FILE, JSON.stringify(journal, null, 2));
    this.#seen = true;
    return journal;
  }

  async #backUp(text, name) {
    const folder = await this.#folder.getDirectoryHandle('backups', { create: true });
    if (await readText(folder, name) != null) return;
    await writeText(folder, name, text);
    const daily = [];
    for await (const key of folder.keys()) if (DAILY.test(key)) daily.push(key);
    for (const old of daily.sort().slice(0, -BACKUPS_TO_KEEP)) await folder.removeEntry(old);
  }
}

/** A folder that forgets everything when the page closes. */
export class MemoryFolder {
  #files = new Map();
  #folders = new Map();

  async getFileHandle(name, { create = false } = {}) {
    if (!this.#files.has(name) && !create) throw new DOMException(name, 'NotFoundError');
    return {
      getFile: async () => new Blob([this.#files.get(name)]),
      createWritable: async () => ({ write: async (text) => { this.#files.set(name, text); }, close: async () => {} }),
    };
  }
  async getDirectoryHandle(name) {
    if (!this.#folders.has(name)) this.#folders.set(name, new MemoryFolder());
    return this.#folders.get(name);
  }
  async* keys() { yield* this.#files.keys(); }
  async removeEntry(name) { this.#files.delete(name); }
}
