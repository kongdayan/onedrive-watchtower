import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import v8 from 'node:v8';

export interface LevelDbEntry {
  key: Buffer;
  value: Buffer;
  seq: bigint;
  valType: number;
}

export interface DecodedIdbRecord {
  key: unknown;
  value: unknown;
  fromBlob: boolean;
  blobRelPath?: string;
}

export interface DecodedIdbStore {
  dbId: number;
  dbName: string;
  osId: number;
  osName: string;
  records: DecodedIdbRecord[];
}

export interface LoadedTeamsIdb {
  dbNames: Map<number, string>;
  osNames: Map<string, string>;
  stores: Map<string, DecodedIdbStore>;
  liveEntryCount: number;
  skippedBlobs: number;
}

function byteAt(buf: Buffer, index: number): number {
  const b = buf[index];
  if (b === undefined) throw new Error(`Buffer out of bounds at ${index}`);
  return b;
}

export function snappyUncompress(buf: Buffer): Buffer {
  let pos = 0;
  const len = buf.length;
  let uncompLen = 0;
  let shift = 0;
  while (pos < len) {
    const b = byteAt(buf, pos++);
    uncompLen |= (b & 0x7f) << shift;
    if ((b & 0x80) === 0) break;
    shift += 7;
  }
  const out = Buffer.allocUnsafe(uncompLen);
  let outPos = 0;

  while (pos < len) {
    const tag = byteAt(buf, pos++);
    const type = tag & 0x03;
    if (type === 0) {
      let litLen = (tag >>> 2) + 1;
      if (litLen > 60) {
        const extraBytes = litLen - 60;
        litLen = 0;
        for (let i = 0; i < extraBytes; i++) {
          litLen |= byteAt(buf, pos++) << (8 * i);
        }
        litLen += 1;
      }
      buf.copy(out, outPos, pos, pos + litLen);
      pos += litLen;
      outPos += litLen;
    } else {
      let copyLen = 0;
      let offset = 0;
      if (type === 1) {
        copyLen = ((tag >>> 2) & 0x07) + 4;
        offset = ((tag & 0xe0) << 3) | byteAt(buf, pos++);
      } else if (type === 2) {
        copyLen = (tag >>> 2) + 1;
        offset = byteAt(buf, pos) | (byteAt(buf, pos + 1) << 8);
        pos += 2;
      } else {
        copyLen = (tag >>> 2) + 1;
        offset =
          (byteAt(buf, pos) |
            (byteAt(buf, pos + 1) << 8) |
            (byteAt(buf, pos + 2) << 16) |
            (byteAt(buf, pos + 3) << 24)) >>>
          0;
        pos += 4;
      }
      if (offset === 0 || offset > outPos) {
        throw new Error(`Invalid snappy offset ${offset} at outPos ${outPos}`);
      }
      let src = outPos - offset;
      for (let i = 0; i < copyLen; i++) {
        out[outPos++] = byteAt(out, src++);
      }
    }
  }
  if (outPos !== uncompLen) {
    throw new Error(`Snappy length mismatch: got ${outPos}, expected ${uncompLen}`);
  }
  return out;
}

export function readVarint(buf: Buffer, offset: number): { value: number; bigint: bigint; next: number } {
  let result = 0n;
  let shift = 0n;
  let pos = offset;
  while (pos < buf.length) {
    const b = byteAt(buf, pos++);
    result |= BigInt(b & 0x7f) << shift;
    if ((b & 0x80) === 0) return { value: Number(result), bigint: result, next: pos };
    shift += 7n;
  }
  throw new Error('Truncated varint');
}

function readLEInt(buf: Buffer, offset: number, length: number): number {
  let val = 0n;
  for (let i = 0; i < length; i++) {
    val |= BigInt(byteAt(buf, offset + i)) << BigInt(8 * i);
  }
  return Number(val);
}

function readLogRecords(buf: Buffer): Buffer[] {
  const BLOCK_SIZE = 32768;
  const records: Buffer[] = [];
  let pos = 0;
  let fragments: Buffer[] = [];

  while (pos < buf.length) {
    const blockOffset = pos % BLOCK_SIZE;
    const remaining = BLOCK_SIZE - blockOffset;
    if (remaining < 7) {
      pos += remaining;
      continue;
    }
    if (pos + 7 > buf.length) break;
    const length = buf.readUInt16LE(pos + 4);
    const type = byteAt(buf, pos + 6);
    pos += 7;
    if (type === 0 && length === 0) {
      pos += remaining - 7;
      continue;
    }
    if (pos + length > buf.length) break;
    const data = buf.subarray(pos, pos + length);
    pos += length;

    if (type === 1) {
      records.push(data);
      fragments = [];
    } else if (type === 2) {
      fragments = [data];
    } else if (type === 3) {
      fragments.push(data);
    } else if (type === 4) {
      fragments.push(data);
      records.push(Buffer.concat(fragments));
      fragments = [];
    }
  }
  return records;
}

function decodeBlock(fileBuf: Buffer, offset: number, size: number): Array<{ key: Buffer; value: Buffer }> {
  const raw = fileBuf.subarray(offset, offset + size);
  const compType = byteAt(fileBuf, offset + size);
  let data: Buffer;
  if (compType === 0) {
    data = raw;
  } else if (compType === 1) {
    data = snappyUncompress(raw);
  } else {
    throw new Error(`Unsupported LevelDB block compression type: ${compType}`);
  }
  const numRestarts = data.readUInt32LE(data.length - 4);
  const limit = data.length - 4 - numRestarts * 4;
  const entries: Array<{ key: Buffer; value: Buffer }> = [];
  let pos = 0;
  let prevKey: Buffer = Buffer.alloc(0);
  while (pos < limit) {
    const r1 = readVarint(data, pos);
    pos = r1.next;
    const r2 = readVarint(data, pos);
    pos = r2.next;
    const r3 = readVarint(data, pos);
    pos = r3.next;
    const keyDelta = data.subarray(pos, pos + r2.value);
    pos += r2.value;
    const value = data.subarray(pos, pos + r3.value);
    pos += r3.value;
    const key =
      r1.value === 0 ? Buffer.from(keyDelta) : Buffer.concat([prevKey.subarray(0, r1.value), keyDelta]);
    prevKey = key;
    entries.push({ key, value });
  }
  return entries;
}

function readSSTable(filePath: string): LevelDbEntry[] {
  const buf = fs.readFileSync(filePath);
  if (buf.length < 48) return [];
  const footer = buf.subarray(buf.length - 48);
  const magicLo = footer.readUInt32LE(40);
  const magicHi = footer.readUInt32LE(44);
  if (magicLo !== 0x8b80fb57 || magicHi !== 0xdb477524) {
    throw new Error(`Bad SSTable magic in ${path.basename(filePath)}`);
  }
  let p = 0;
  p = readVarint(footer, p).next;
  p = readVarint(footer, p).next;
  const idxOff = readVarint(footer, p);
  p = idxOff.next;
  const idxSize = readVarint(footer, p);
  const indexEntries = decodeBlock(buf, idxOff.value, idxSize.value);

  const results: LevelDbEntry[] = [];
  for (const ie of indexEntries) {
    const dhOff = readVarint(ie.value, 0);
    const dhSize = readVarint(ie.value, dhOff.next);
    const dataEntries = decodeBlock(buf, dhOff.value, dhSize.value);
    for (const de of dataEntries) {
      if (de.key.length < 8) continue;
      const userKey = de.key.subarray(0, de.key.length - 8);
      const tag = de.key.readBigUInt64LE(de.key.length - 8);
      const valType = Number(tag & 0xffn);
      const seq = tag >> 8n;
      results.push({ key: userKey, value: de.value, seq, valType });
    }
  }
  return results;
}

function readWAL(filePath: string): LevelDbEntry[] {
  const buf = fs.readFileSync(filePath);
  const records = readLogRecords(buf);
  const results: LevelDbEntry[] = [];
  for (const rec of records) {
    if (rec.length < 12) continue;
    let seq = rec.readBigUInt64LE(0);
    const count = rec.readUInt32LE(8);
    let pos = 12;
    for (let i = 0; i < count && pos < rec.length; i++) {
      const valType = byteAt(rec, pos++);
      const kLen = readVarint(rec, pos);
      pos = kLen.next;
      const key = rec.subarray(pos, pos + kLen.value);
      pos += kLen.value;
      let value: Buffer = Buffer.alloc(0);
      if (valType === 1) {
        const vLen = readVarint(rec, pos);
        pos = vLen.next;
        value = rec.subarray(pos, pos + vLen.value);
        pos += vLen.value;
      }
      results.push({ key, value, seq, valType });
      seq += 1n;
    }
  }
  return results;
}

function readManifestLiveFiles(dir: string) {
  const current = fs.readFileSync(path.join(dir, 'CURRENT'), 'utf8').trim();
  const buf = fs.readFileSync(path.join(dir, current));
  const records = readLogRecords(buf);
  const liveFiles = new Map<number, number>();
  let logNumber = 0;
  let prevLogNumber = 0;
  for (const rec of records) {
    let pos = 0;
    while (pos < rec.length) {
      const tagR = readVarint(rec, pos);
      const tag = tagR.value;
      pos = tagR.next;
      if (tag === 1) {
        const l = readVarint(rec, pos);
        pos = l.next + l.value;
      } else if (tag === 2) {
        const v = readVarint(rec, pos);
        logNumber = v.value;
        pos = v.next;
      } else if (tag === 3 || tag === 4) {
        pos = readVarint(rec, pos).next;
      } else if (tag === 5) {
        pos = readVarint(rec, pos).next;
        const l = readVarint(rec, pos);
        pos = l.next + l.value;
      } else if (tag === 6) {
        pos = readVarint(rec, pos).next;
        const fn = readVarint(rec, pos);
        pos = fn.next;
        liveFiles.delete(fn.value);
      } else if (tag === 7) {
        const lv = readVarint(rec, pos);
        pos = lv.next;
        const fn = readVarint(rec, pos);
        pos = fn.next;
        pos = readVarint(rec, pos).next;
        const s1 = readVarint(rec, pos);
        pos = s1.next + s1.value;
        const s2 = readVarint(rec, pos);
        pos = s2.next + s2.value;
        liveFiles.set(fn.value, lv.value);
      } else if (tag === 9) {
        const v = readVarint(rec, pos);
        prevLogNumber = v.value;
        pos = v.next;
      } else {
        throw new Error(`Unknown LevelDB manifest tag ${tag}`);
      }
    }
  }
  return { liveFiles, logNumber, prevLogNumber };
}

export function loadLevelDB(dir: string): { live: LevelDbEntry[]; liveFileCount: number; logNumber: number } {
  const { liveFiles, logNumber, prevLogNumber } = readManifestLiveFiles(dir);
  const entries = new Map<string, LevelDbEntry>();

  const ingest = (list: LevelDbEntry[]) => {
    for (const item of list) {
      const kHex = item.key.toString('hex');
      const prev = entries.get(kHex);
      if (!prev || item.seq > prev.seq) entries.set(kHex, item);
    }
  };

  for (const [fileNum] of liveFiles) {
    const base = String(fileNum).padStart(6, '0');
    const ldbPath = path.join(dir, base + '.ldb');
    const sstPath = path.join(dir, base + '.sst');
    if (fs.existsSync(ldbPath)) ingest(readSSTable(ldbPath));
    else if (fs.existsSync(sstPath)) ingest(readSSTable(sstPath));
  }

  for (const fname of fs.readdirSync(dir)) {
    if (fname.endsWith('.log')) {
      const num = parseInt(fname.slice(0, -4), 10);
      if (num >= logNumber || num === prevLogNumber) {
        ingest(readWAL(path.join(dir, fname)));
      }
    }
  }

  const live: LevelDbEntry[] = [];
  for (const item of entries.values()) {
    if (item.valType === 1) live.push(item);
  }
  return { live, liveFileCount: liveFiles.size, logNumber };
}

export function decodeUTF16BE(buf: Buffer): string {
  const swapped = Buffer.allocUnsafe(buf.length);
  for (let i = 0; i + 1 < buf.length; i += 2) {
    swapped[i] = byteAt(buf, i + 1);
    swapped[i + 1] = byteAt(buf, i);
  }
  return swapped.toString('utf16le');
}

export function decodeStringWithLength(buf: Buffer, pos: number): { value: string; next: number } {
  const lenR = readVarint(buf, pos);
  const start = lenR.next;
  const byteLen = lenR.value * 2;
  return {
    value: decodeUTF16BE(buf.subarray(start, start + byteLen)),
    next: start + byteLen,
  };
}

export function decodeKeyPrefix(buf: Buffer): {
  dbId: number;
  osId: number;
  idxId: number;
  next: number;
} {
  const raw = byteAt(buf, 0);
  const dbBytes = ((raw & 0xe0) >> 5) + 1;
  const osBytes = ((raw & 0x1c) >> 2) + 1;
  const idxBytes = (raw & 0x03) + 1;
  let pos = 1;
  const dbId = readLEInt(buf, pos, dbBytes);
  pos += dbBytes;
  const osId = readLEInt(buf, pos, osBytes);
  pos += osBytes;
  const idxId = readLEInt(buf, pos, idxBytes);
  pos += idxBytes;
  return { dbId, osId, idxId, next: pos };
}

export function decodeIDBKey(buf: Buffer, pos: number): { value: unknown; next: number } {
  if (pos >= buf.length) return { value: undefined, next: pos };
  const type = byteAt(buf, pos++);
  switch (type) {
    case 0:
      return { value: null, next: pos };
    case 1:
      return decodeStringWithLength(buf, pos);
    case 2:
      return { value: new Date(buf.readDoubleLE(pos)), next: pos + 8 };
    case 3:
      return { value: buf.readDoubleLE(pos), next: pos + 8 };
    case 4: {
      const lenR = readVarint(buf, pos);
      let p = lenR.next;
      const arr: unknown[] = [];
      for (let i = 0; i < lenR.value; i++) {
        const el = decodeIDBKey(buf, p);
        arr.push(el.value);
        p = el.next;
      }
      return { value: arr, next: p };
    }
    case 5:
      return { value: '<MinKey>', next: pos };
    case 6: {
      const lenR = readVarint(buf, pos);
      const start = lenR.next;
      return { value: buf.subarray(start, start + lenR.value), next: start + lenR.value };
    }
    default:
      return { value: `<UnknownKeyType:${type}>`, next: buf.length };
  }
}

function copyDirIgnoringLocks(srcDir: string, dstDir: string) {
  fs.mkdirSync(dstDir, { recursive: true });
  for (const entry of fs.readdirSync(srcDir, { withFileTypes: true })) {
    if (entry.name === 'LOCK' || entry.name === 'LOG' || entry.name === 'LOG.old') continue;
    const src = path.join(srcDir, entry.name);
    const dst = path.join(dstDir, entry.name);
    try {
      if (entry.isDirectory()) {
        copyDirIgnoringLocks(src, dst);
      } else if (entry.isFile()) {
        fs.copyFileSync(src, dst);
      }
    } catch {
      /* Ignore transient LevelDB compaction files that disappear mid-copy. */
    }
  }
}

export function resolveSiblingBlobDir(levelDbDir: string): string | null {
  const clean = levelDbDir.replace(/[/\\]+$/, '');
  const candidate = clean.endsWith('.leveldb')
    ? clean.slice(0, -'.leveldb'.length) + '.blob'
    : clean + '.blob';
  return fs.existsSync(candidate) ? candidate : null;
}

/**
 * Auto-discovers Microsoft Teams (New Teams / WebView2) local IndexedDB path on macOS & Windows.
 */
export function discoverLocalTeamsIndexedDbPath(homeDir = os.homedir()): string | null {
  const targetName = 'https_teams.microsoft.com_0.indexeddb.leveldb';
  const candidates: string[] = [
    path.join(
      homeDir,
      'Library/Containers/com.microsoft.teams2/Data/Library/Application Support/Microsoft/MSTeams/EBWebView/WV2Profile_tfw/IndexedDB',
      targetName,
    ),
    path.join(
      homeDir,
      'Library/Group Containers/UBF8T346G9.com.microsoft.teams/Library/Application Support/Microsoft/MSTeams/EBWebView/WV2Profile_tfw/IndexedDB',
      targetName,
    ),
  ];

  const localAppData = process.env.LOCALAPPDATA;
  if (localAppData) {
    candidates.push(
      path.join(
        localAppData,
        'Packages/MSTeams_8wekyb3d8bbwe/LocalCache/Microsoft/MSTeams/EBWebView/WV2Profile_tfw/IndexedDB',
        targetName,
      ),
    );
  }

  for (const c of candidates) {
    if (fs.existsSync(path.join(c, 'CURRENT'))) return c;
  }

  // Fallback: scan any EBWebView profile under macOS Teams container
  const ebRoot = path.join(
    homeDir,
    'Library/Containers/com.microsoft.teams2/Data/Library/Application Support/Microsoft/MSTeams/EBWebView',
  );
  if (fs.existsSync(ebRoot)) {
    try {
      for (const prof of fs.readdirSync(ebRoot, { withFileTypes: true })) {
        if (!prof.isDirectory()) continue;
        const p = path.join(ebRoot, prof.name, 'IndexedDB', targetName);
        if (fs.existsSync(path.join(p, 'CURRENT'))) return p;
      }
    } catch {
      /* Ignore unreadable container folders. */
    }
  }
  return null;
}

/**
 * Safely copies the live Teams IndexedDB (and sibling .blob store) into a temporary directory,
 * deserializes all LevelDB + Snappy + Blink SSV + V8 records in memory, and removes the temp copy.
 */
export function loadAllTeamsIDB(
  levelDbDir: string,
  options: { copyToTemp?: boolean } = { copyToTemp: true },
): LoadedTeamsIdb {
  if (!fs.existsSync(path.join(levelDbDir, 'CURRENT'))) {
    throw new Error(`无效的 Teams IndexedDB 目录（缺少 CURRENT 文件）：${levelDbDir}`);
  }
  const sourceBlobDir = resolveSiblingBlobDir(levelDbDir);
  let tempRoot: string | null = null;
  let readLdbDir = levelDbDir;
  let readBlobDir = sourceBlobDir;

  try {
    if (options.copyToTemp !== false) {
      tempRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'watchtower-teams-idb-'));
      readLdbDir = path.join(tempRoot, 'leveldb');
      copyDirIgnoringLocks(levelDbDir, readLdbDir);
      if (sourceBlobDir) {
        readBlobDir = path.join(tempRoot, 'blob');
        copyDirIgnoringLocks(sourceBlobDir, readBlobDir);
      }
    }

    const db = loadLevelDB(readLdbDir);
    const dbNames = new Map<number, string>();
    const osNames = new Map<string, string>();
    const blobEntries = new Map<string, Array<{ type: number; blobNum: number; size: number }>>();

    for (const { key, value } of db.live) {
      const p = decodeKeyPrefix(key);
      const rest = key.subarray(p.next);
      if (p.dbId === 0 && p.osId === 0 && p.idxId === 0 && rest[0] === 201) {
        const origin = decodeStringWithLength(rest, 1);
        const name = decodeStringWithLength(rest, origin.next);
        dbNames.set(readLEInt(value, 0, value.length), name.value);
      } else if (p.dbId > 0 && p.osId === 0 && p.idxId === 0 && rest[0] === 50) {
        const osR = readVarint(rest, 1);
        if (rest[osR.next] === 0) {
          osNames.set(`${p.dbId}:${osR.value}`, decodeUTF16BE(value));
        }
      } else if (p.dbId > 0 && p.osId > 0 && p.idxId === 3) {
        const kHex = key.subarray(p.next).toString('hex');
        const list: Array<{ type: number; blobNum: number; size: number }> = [];
        let pos = 0;
        while (pos < value.length) {
          const type = byteAt(value, pos++);
          if (type === 0 || type === 1) {
            const numR = readVarint(value, pos);
            pos = numR.next;
            const mimeLen = readVarint(value, pos);
            pos = mimeLen.next + mimeLen.value * 2;
            const sizeR = readVarint(value, pos);
            pos = sizeR.next;
            if (type === 1) {
              const nameLen = readVarint(value, pos);
              pos = nameLen.next + nameLen.value * 2;
              const mtime = readVarint(value, pos);
              pos = mtime.next;
            }
            list.push({ type, blobNum: numR.value, size: sizeR.value });
          } else {
            break;
          }
        }
        blobEntries.set(`${p.dbId}:${p.osId}:${kHex}`, list);
      }
    }

    const unwrapPayload = (
      buf: Buffer,
      dbId: number,
      osId: number,
      rawKeyHex: string,
    ): { value: unknown; fromBlob: boolean; blobRelPath?: string } => {
      let cur = buf;
      let fromBlob = false;
      let blobRelPath: string | undefined;
      for (let depth = 0; depth < 4; depth++) {
        if (cur.length >= 3 && cur[0] === 0xff && cur[1] === 0x11) {
          const wrapType = cur[2];
          if (wrapType === 0x02) {
            cur = snappyUncompress(cur.subarray(3));
            continue;
          }
          if (wrapType === 0x01) {
            const sizeR = readVarint(cur, 3);
            const idxR = readVarint(cur, sizeR.next);
            const list = blobEntries.get(`${dbId}:${osId}:${rawKeyHex}`);
            const entry = list?.[idxR.value];
            if (!entry || !readBlobDir) throw new Error('Missing external IndexedDB blob entry');
            const bn = entry.blobNum;
            const rel = path.posix.join(
              dbId.toString(16),
              ((bn >> 8) & 0xff).toString(16).padStart(2, '0'),
              bn.toString(16),
            );
            const blobPath = path.join(readBlobDir, rel);
            cur = fs.readFileSync(blobPath);
            fromBlob = true;
            blobRelPath = rel;
            continue;
          }
        }
        break;
      }
      let pos = 0;
      const b0 = cur[0];
      const b1 = cur[1];
      if (b0 === 0xff && b1 !== undefined && b1 >= 0x10 && b1 <= 0x20) {
        pos = 2;
        if (cur[pos] === 0xfe) pos += 1 + 8 + 4;
      }
      const v8buf = Buffer.from(cur.subarray(pos));
      if (v8buf[0] === 0xff && v8buf[1] === 0x10) v8buf[1] = 0x0f;
      return { value: v8.deserialize(v8buf), fromBlob, blobRelPath };
    };

    const stores = new Map<string, DecodedIdbStore>();
    let skippedBlobs = 0;
    for (const { key, value } of db.live) {
      const p = decodeKeyPrefix(key);
      if (p.dbId > 0 && p.osId > 0 && p.idxId === 1) {
        const id = `${p.dbId}:${p.osId}`;
        const ver = readVarint(value, 0);
        const payload = value.subarray(ver.next);
        const rawKeyHex = key.subarray(p.next).toString('hex');
        const k = decodeIDBKey(key, p.next).value;
        try {
          const decoded = unwrapPayload(payload, p.dbId, p.osId, rawKeyHex);
          let store = stores.get(id);
          if (!store) {
            store = {
              dbId: p.dbId,
              dbName: dbNames.get(p.dbId) ?? `DB#${p.dbId}`,
              osId: p.osId,
              osName: osNames.get(id) ?? `OS#${p.osId}`,
              records: [],
            };
            stores.set(id, store);
          }
          store.records.push({
            key: k,
            value: decoded.value,
            fromBlob: decoded.fromBlob,
            blobRelPath: decoded.blobRelPath,
          });
        } catch {
          skippedBlobs += 1;
        }
      }
    }

    return { dbNames, osNames, stores, liveEntryCount: db.live.length, skippedBlobs };
  } finally {
    if (tempRoot) {
      try {
        fs.rmSync(tempRoot, { recursive: true, force: true });
      } catch {
        /* Best-effort cleanup of temp snapshot copy. */
      }
    }
  }
}
