// Opens XLS files that are protected with a password: [MS-XLS] 2.2.10 and
// [MS-OFFCRYPTO] RC4 encryption, in the form of Excel 97 and that of Excel 2002,
// and the XOR masking of still older versions.
import { md5, sha1 } from "@noble/hashes/legacy.js";
import { openOle } from "./ole.mjs";
import { concat, failure, number, same, wide } from "./shared.mjs";

const BLOCK = 1024;
const FILEPASS = 0x2f;
const BOUNDSHEET = 0x85;
const INTERFACE_END = 0xe2;
// Records that are never encrypted.
const PLAIN = new Set([0x809, FILEPASS, 0xe1, 0x138, 0x194, 0x195, 0x196]);

function rc4(key, data) {
  const state = Uint8Array.from({ length: 256 }, (_, index) => index);
  for (let i = 0, j = 0; i < 256; i += 1) {
    j = (j + state[i] + key[i % key.length]) & 255;
    [state[i], state[j]] = [state[j], state[i]];
  }
  const out = new Uint8Array(data.length);
  for (let n = 0, i = 0, j = 0; n < data.length; n += 1) {
    i = (i + 1) & 255;
    j = (j + state[i]) & 255;
    [state[i], state[j]] = [state[j], state[i]];
    out[n] = data[n] ^ state[(state[i] + state[j]) & 255];
  }
  return out;
}

/** Calls `visit` for every record of a workbook stream until it returns true. */
function eachRecord(stream, visit) {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  for (let at = 0; at + 4 <= stream.length;) {
    const [kind, length] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
    if (visit(kind, at, length)) return;
    at += 4 + length;
  }
}

const streamName = (file) => (file.has("Workbook") ? "Workbook" : "Book");

/** The settings of the protection, or null without one. */
export function protectionOf(file) {
  const stream = file.read(streamName(file));
  if (!stream) return null;
  let found = null;
  eachRecord(stream, (kind, at, length) => {
    if (kind === FILEPASS) found = { at, body: stream.subarray(at + 4, at + 4 + length) };
    // The sheets follow the first end of file record.
    return found || kind === 0x0a;
  });
  if (!found) return null;
  return { body: found.body, stream };
}

/** One key for every block, once the password is known to fit. */
function keysOf(body, password) {
  const view = new DataView(body.buffer, body.byteOffset, body.byteLength);
  const [major, minor] = [view.getUint16(2, true), view.getUint16(4, true)];
  const secret = wide(password);
  let keyOf;
  let verifier;
  let expected;
  let hash;
  if (major === 1 && minor === 1 && body.length >= 54) {
    const start = concat(md5(secret).subarray(0, 5), body.subarray(6, 22));
    const base = md5(concat(...Array.from({ length: 16 }, () => start))).subarray(0, 5);
    keyOf = (block) => md5(concat(base, number(block)));
    [verifier, expected, hash] = [body.subarray(22, 38), body.subarray(38, 54), md5];
  } else if (major >= 2 && major <= 4 && minor === 2) {
    const header = 14;
    const size = view.getUint32(10, true);
    const at = header + size;
    if (at + 60 > body.length || view.getUint32(header + 8, true) !== 0x6801) throw failure("unsupported");
    const bits = view.getUint32(header + 16, true) || 40;
    if (bits < 40 || bits > 128 || bits % 8) throw failure("unsupported");
    const base = sha1(concat(body.subarray(at + 4, at + 20), secret));
    keyOf = (block) => {
      const key = sha1(concat(base, number(block))).slice(0, bits === 40 ? 16 : bits / 8);
      return bits === 40 ? key.fill(0, 5) : key;
    };
    [verifier, expected, hash] = [body.subarray(at + 20, at + 36), body.subarray(at + 40, at + 60), sha1];
  } else throw failure("unsupported");
  const plain = rc4(keyOf(0), concat(verifier, expected));
  if (!same(hash(plain.subarray(0, 16)), plain.subarray(16))) throw failure("wrong");
  return keyOf;
}

const turn = (byte, bits) => ((byte << bits) | (byte >> (8 - bits))) & 255;
const FILL = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00];

/** The sixteen bytes that mask a file, made from the password and a key in the file. */
function maskOf(body, password) {
  const [key, check] = [body[0] | (body[1] << 8), body[2] | (body[3] << 8)];
  const letters = Array.from(password, (sign) => sign.charCodeAt(0));
  // Other letters were stored in the code page of the computer that made the file.
  if (letters.some((letter) => letter > 126)) throw failure("unsupported");
  if (!letters.length || letters.length > 15) throw failure("wrong");
  let sum = 0;
  for (const value of [...letters].reverse().concat(letters.length)) sum = (((sum >> 14) & 1) | ((sum << 1) & 0x7fff)) ^ value;
  if ((sum ^ 0xce4b) !== check) throw failure("wrong");
  return [...letters, ...FILL].slice(0, 16).map((value, index) => turn(value ^ (index % 2 ? key >> 8 : key & 255), 2));
}

/** The file without its protection. */
export function unlockXls(bytes, password) {
  const file = openOle(bytes);
  const lock = file && protectionOf(file);
  if (!lock) throw failure("unsupported");
  const { stream, body } = lock;
  const out = new Uint8Array(stream.length);
  // The first number tells the method. Files from before Excel 97 do not have it.
  if (body.length > 6 && body[0] === 1) {
    const keyOf = keysOf(body, password);
    for (let at = 0; at < stream.length; at += BLOCK) out.set(rc4(keyOf(at / BLOCK), stream.subarray(at, at + BLOCK)), at);
  } else {
    const mask = maskOf(body.length >= 6 ? body.subarray(2) : body, password);
    eachRecord(stream, (_, at, length) => {
      const start = at + 4;
      for (let index = start; index < Math.min(start + length, stream.length); index += 1)
        out[index] = turn(stream[index], 3) ^ mask[(index + length) % 16];
    });
  }
  const view = new DataView(out.buffer);
  eachRecord(stream, (kind, at, length) => {
    // The heads of records are stored as they are, and so is the place of a sheet.
    const plain = PLAIN.has(kind) ? length : kind === BOUNDSHEET ? 4 : 0;
    out.set(stream.subarray(at, at + 4 + plain), at);
    if (kind === FILEPASS) view.setUint16(at, INTERFACE_END, true);
  });
  return file.replace(streamName(file), out);
}
