// Reads OLE compound files, the container of XLS and of protected Office documents.

const FREE = 0xfffffffa;

/** Where a stream lies in the file, or null when the bytes are not such a file. */
export function openOle(bytes) {
  if (bytes.length < 512 || bytes[0] !== 0xd0 || bytes[1] !== 0xcf || bytes[2] !== 0x11 || bytes[3] !== 0xe0) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorSize = 1 << view.getUint16(30, true);
  if (sectorSize !== 512 && sectorSize !== 4096) return null;
  const sectors = Math.ceil(bytes.length / sectorSize);
  const perSector = sectorSize / 4;
  const offsetOf = (sector) => (sector + 1) * sectorSize;
  const read32 = (at) => (at + 4 <= bytes.length ? view.getUint32(at, true) : FREE);

  // Where the table of sectors is. The header has room for 109 places, large files hold the others.
  const tables = [];
  for (let index = 0; index < 109; index += 1) tables.push(read32(76 + index * 4));
  let more = read32(68);
  for (let guard = 0; more < FREE && guard < sectors; guard += 1) {
    for (let index = 0; index < perSector - 1; index += 1) tables.push(read32(offsetOf(more) + index * 4));
    more = read32(offsetOf(more) + (perSector - 1) * 4);
  }
  const nextOf = (sector) => {
    const table = tables[Math.floor(sector / perSector)] ?? FREE;
    return table < FREE ? read32(offsetOf(table) + (sector % perSector) * 4) : FREE;
  };
  /** The sectors of a stream, one after the other. A loop in the file ends after `limit`. */
  const chain = (start, next, limit) => {
    const list = [];
    for (let sector = start; sector < FREE && list.length < limit; sector = next(sector)) list.push(sector);
    return list;
  };

  const entries = [];
  for (const sector of chain(read32(48), nextOf, Math.min(sectors, 4096))) {
    const start = offsetOf(sector);
    if (start + sectorSize > bytes.length) break;
    for (let at = start; at < start + sectorSize; at += 128) {
      const length = view.getUint16(at + 64, true);
      if (length < 2 || length > 64) continue;
      let name = "";
      for (let index = 0; index < length - 2; index += 2) name += String.fromCharCode(view.getUint16(at + index, true));
      entries.push({ name, kind: bytes[at + 66], start: read32(at + 116), size: read32(at + 120) });
    }
  }

  // Every part of a stream as [place in the file, length].
  const pieces = (places, size, step) => {
    const list = [];
    for (let index = 0; index < places.length && index * step < size; index += 1) {
      const length = Math.min(step, size - index * step, bytes.length - places[index]);
      if (length > 0) list.push([places[index], length]);
    }
    return list;
  };
  const large = ({ start, size }) => {
    const list = chain(start, nextOf, Math.min(sectors, Math.ceil(size / sectorSize)));
    return pieces(list.map(offsetOf), size, sectorSize);
  };
  const locate = (name) => {
    const entry = entries.find((item) => item.kind === 2 && item.name === name);
    if (!entry) return null;
    if (entry.size >= read32(56)) return large(entry);
    // Small streams share the stream of the root and have a table of their own.
    const root = entries.find((item) => item.kind === 5);
    if (!root) return null;
    const home = large(root);
    const table = large({ start: read32(60), size: read32(64) * sectorSize });
    const next = (sector) => {
      const part = table[Math.floor(sector / perSector)];
      return part ? read32(part[0] + (sector % perSector) * 4) : FREE;
    };
    const perHome = sectorSize / 64;
    const places = chain(entry.start, next, Math.ceil(entry.size / 64))
      .map((sector) => (home[Math.floor(sector / perHome)]?.[0] ?? bytes.length) + (sector % perHome) * 64);
    return pieces(places, entry.size, 64);
  };

  return {
    has: (name) => entries.some((item) => item.kind === 2 && item.name === name),
    read(name) {
      const list = locate(name);
      if (!list) return null;
      const out = new Uint8Array(list.reduce((sum, [, length]) => sum + length, 0));
      let at = 0;
      for (const [place, length] of list) {
        out.set(bytes.subarray(place, place + length), at);
        at += length;
      }
      return out;
    },
    /** A copy of the file in which the stream has other content of the same length. */
    replace(name, content) {
      const out = bytes.slice();
      let at = 0;
      for (const [place, length] of locate(name)) {
        out.set(content.subarray(at, at + length), place);
        at += length;
      }
      return out;
    },
  };
}
