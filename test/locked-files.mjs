// Makes workbooks that are protected with a password, for the tests.
import { createCipheriv, createHash, pbkdf2Sync, randomBytes } from "node:crypto";
import { deflateRawSync } from "node:zlib";
import { argon2id } from "@noble/hashes/argon2.js";
import { createRequire } from "node:module";
import JSZip from "jszip";
import { blowfish } from "../unlock/old-ciphers.mjs";

const { CFB } = createRequire(import.meta.url)("../docs/vendor/xlsx.full.min.js");

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** An OLE file with these streams. Each needs at least 4096 bytes, as shorter ones are stored in another way. */
export function makeOle(streams) {
  const SIZE = 512;
  const names = Object.keys(streams);
  const sectorsOf = (bytes) => Math.ceil(bytes.length / SIZE);
  const used = 1 + names.reduce((sum, name) => sum + sectorsOf(streams[name]), 0);
  let tables = 1;
  // The header has room for the places of 109 tables, lists after the content hold the others.
  const listsFor = (count) => Math.ceil(Math.max(0, count - 109) / 127);
  while (tables * 128 < used + tables + listsFor(tables)) tables += 1;
  const lists = Buffer.alloc(listsFor(tables) * SIZE, 0xff);
  const table = Buffer.alloc(tables * SIZE, 0xff);
  const directory = Buffer.alloc(SIZE);
  const entry = (index, name, kind, start, size) => {
    directory.write(name, index * 128, "utf16le");
    directory.writeUInt16LE(name.length * 2 + 2, index * 128 + 64);
    directory[index * 128 + 66] = kind;
    directory.writeUInt32LE(start, index * 128 + 116);
    directory.writeUInt32LE(size, index * 128 + 120);
  };
  for (let index = 0; index < tables; index += 1) table.writeUInt32LE(0xfffffffd, index * 4);
  table.writeUInt32LE(0xfffffffe, tables * 4);
  entry(0, "Root Entry", 5, 0xfffffffe, 0);
  const bodies = [];
  let at = tables + 1;
  names.forEach((name, index) => {
    const bytes = streams[name];
    entry(index + 1, name, 2, at, bytes.length);
    const count = sectorsOf(bytes);
    for (let step = 0; step < count; step += 1) table.writeUInt32LE(step === count - 1 ? 0xfffffffe : at + step + 1, (at + step) * 4);
    bodies.push(bytes, Buffer.alloc(count * SIZE - bytes.length));
    at += count;
  });
  const header = Buffer.alloc(SIZE, 0xff);
  header.fill(0, 0, 76);
  Buffer.from("d0cf11e0a1b11ae1", "hex").copy(header);
  header.writeUInt16LE(9, 30);
  header.writeUInt32LE(tables, 44);
  header.writeUInt32LE(tables, 48);
  header.writeUInt32LE(4096, 56);
  header.writeUInt32LE(0xfffffffe, 60);
  header.writeUInt32LE(lists.length ? at : 0xfffffffe, 68);
  for (let index = 0; index < tables; index += 1) {
    if (index < 109) header.writeUInt32LE(index, 76 + index * 4);
    else lists.writeUInt32LE(index, Math.floor((index - 109) / 127) * SIZE + ((index - 109) % 127) * 4);
  }
  for (let end = SIZE; end <= lists.length; end += SIZE) lists.writeUInt32LE(end === lists.length ? 0xfffffffe : at + end / SIZE, end - 4);
  return Buffer.concat([header, table, directory, ...bodies, lists]);
}

const hashOf = (name, ...parts) => createHash(name).update(Buffer.concat(parts)).digest();
const encrypt = (algorithm, key, iv, bytes) => {
  const cipher = createCipheriv(algorithm, key, iv).setAutoPadding(false);
  return Buffer.concat([cipher.update(bytes), cipher.final()]);
};
const padded = (bytes, size = 16) => Buffer.concat([bytes, Buffer.alloc((size - (bytes.length % size)) % size)]);
const uint32 = (...values) => {
  const out = Buffer.alloc(values.length * 4);
  values.forEach((value, index) => out.writeUInt32LE(value, index * 4));
  return out;
};
const stretch = (name, salt, password, rounds) => {
  let value = hashOf(name, salt, Buffer.from(password, "utf16le"));
  for (let round = 0; round < rounds; round += 1) value = hashOf(name, uint32(round), value);
  return value;
};

/** A Word or PowerPoint file protected with a password, as Office 2010 and later ("agile") or 2007 write it. */
export function lockOffice(bytes, password, { agile = true, triple = false } = {}) {
  const size = Buffer.concat([uint32(bytes.length, 0)]);
  // Triple DES has shorter blocks and keys than AES.
  const [cipher, block, length] = triple ? ["des-ede3-cbc", 8, 24] : ["aes-256-cbc", 16, 32];
  const salt = randomBytes(agile ? block : 16);
  if (!agile) {
    const base = hashOf("sha1", stretch("sha1", salt, password, 50000), uint32(0));
    const block = Buffer.alloc(64, 0x36);
    base.forEach((byte, index) => { block[index] ^= byte; });
    const key = hashOf("sha1", block).subarray(0, 16);
    const open = (data) => encrypt("aes-128-ecb", key, null, padded(data));
    const verifier = randomBytes(16);
    const name = Buffer.from("Microsoft Enhanced RSA and AES Cryptographic Provider\0", "utf16le");
    const info = Buffer.concat([Buffer.from([3, 0, 2, 0]), uint32(0x24, 32 + name.length, 0x24, 0, 0x660e, 0x8004, 128, 0x18, 0, 0), name,
      uint32(16), salt, open(verifier), uint32(20), open(hashOf("sha1", verifier))]);
    return makeOle({ EncryptionInfo: Buffer.concat([info, Buffer.alloc(4096)]), EncryptedPackage: Buffer.concat([size, open(padded(bytes, 4096))]) });
  }
  const rounds = 1000;
  const base = stretch("sha512", salt, password, rounds);
  const close = (purpose, data) => encrypt(cipher, hashOf("sha512", base, Buffer.from(purpose, "hex")).subarray(0, length), salt, padded(data)).toString("base64");
  const [secret, input, bodySalt] = [randomBytes(length === 24 ? 24 : 32), randomBytes(block), randomBytes(block)];
  const parts = [];
  for (let at = 0; at < bytes.length; at += 4096) {
    parts.push(encrypt(cipher, secret, hashOf("sha512", bodySalt, uint32(at / 4096)).subarray(0, block), padded(bytes.subarray(at, at + 4096))));
  }
  const look = `blockSize="${block}" keyBits="${length * 8}" hashSize="64" cipherAlgorithm="${triple ? "3DES" : "AES"}" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"`;
  const xml = `${XML}<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><keyData saltSize="${block}" ${look} saltValue="${bodySalt.toString("base64")}"/>` +
    `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${rounds}" saltSize="${block}" ${look} saltValue="${salt.toString("base64")}" ` +
    `encryptedVerifierHashInput="${close("fea7d2763b4b9e79", input)}" encryptedVerifierHashValue="${close("d7aa0f6d3061344e", hashOf("sha512", input))}" encryptedKeyValue="${close("146e0be7abacd0d6", secret)}"/></keyEncryptor></keyEncryptors></encryption>`;
  return makeOle({ EncryptionInfo: Buffer.concat([Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]), Buffer.from(xml.padEnd(4200))]), EncryptedPackage: Buffer.concat([size, ...parts, Buffer.alloc(4096)]) });
}

/** What programs wrote before 2010: Blowfish in the CFB mode, with a key and a sum from SHA-1. */
function lockOldPart(plain, start, salt) {
  const run = blowfish(new Uint8Array(pbkdf2Sync(start, salt, 1024, 16, "sha1")));
  const iv = randomBytes(8);
  const data = Buffer.alloc(plain.length + 8);
  iv.copy(data);
  for (let at = 0; at < plain.length; at += 8) {
    const mask = Buffer.alloc(8);
    run(data.readUInt32BE(at), data.readUInt32BE(at + 4)).forEach((word, index) => mask.writeUInt32BE(word, index * 4));
    for (let step = 0; step < 8 && at + step < plain.length; step += 1) data[at + 8 + step] = plain[at + step] ^ mask[step];
  }
  const settings = `<manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="${hashOf("sha1", plain.subarray(0, 1024)).toString("base64")}"><manifest:algorithm manifest:algorithm-name="Blowfish CFB" manifest:initialisation-vector="${iv.toString("base64")}"/>` +
    `<manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:key-size="16" manifest:iteration-count="1024" manifest:salt="${salt.toString("base64")}"/></manifest:encryption-data>`;
  return { data: data.subarray(8), settings };
}

/** An OpenDocument file protected with a password, part by part (ODF 1.2) or as a `whole` (LibreOffice 24.2). */
export async function lockOdf(bytes, password, { whole = false, old = false } = {}) {
  const source = await JSZip.loadAsync(bytes);
  const start = hashOf("sha256", Buffer.from(password));
  const salt = randomBytes(16);
  const type = await source.file("mimetype").async("string");
  const entry = (name, size, data) => `<manifest:file-entry manifest:full-path="${name}" manifest:media-type="text/xml" manifest:size="${size}">${data}</manifest:file-entry>`;
  const target = new JSZip();
  target.file("mimetype", type);
  let entries = "";
  if (whole) {
    const iv = randomBytes(12);
    const cipher = createCipheriv("aes-256-gcm", argon2id(start, salt, { t: 3, m: 64, p: 4, dkLen: 32 }), iv);
    target.file("encrypted-package", Buffer.concat([iv, cipher.update(deflateRawSync(bytes)), cipher.final(), cipher.getAuthTag()]));
    entries = entry("encrypted-package", bytes.length, `<manifest:encryption-data><manifest:algorithm manifest:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" manifest:initialisation-vector="${iv.toString("base64")}"/>` +
      '<manifest:start-key-generation manifest:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" manifest:key-size="32"/><manifest:key-derivation manifest:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" ' +
      `loext:argon2-iterations="3" loext:argon2-memory="64" loext:argon2-lanes="4" manifest:salt="${salt.toString("base64")}" manifest:key-size="32"/></manifest:encryption-data>`);
  } else {
    const key = pbkdf2Sync(start, salt, 1024, 32, "sha1");
    for (const file of Object.values(source.files)) {
      if (file.dir || /^(mimetype|META-INF)/.test(file.name)) continue;
      const body = await file.async("nodebuffer");
      const plain = deflateRawSync(body);
      if (old) {
        const { data, settings } = lockOldPart(plain, hashOf("sha1", Buffer.from(password)), salt);
        target.file(file.name, data);
        entries += entry(file.name, body.length, settings);
        continue;
      }
      const iv = randomBytes(16);
      const fill = 16 - (plain.length % 16);
      target.file(file.name, encrypt("aes-256-cbc", key, iv, Buffer.concat([plain, Buffer.alloc(fill, fill)])));
      entries += entry(file.name, body.length, `<manifest:encryption-data manifest:checksum-type="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k" manifest:checksum="${hashOf("sha256", plain.subarray(0, 1024)).toString("base64")}">` +
        `<manifest:algorithm manifest:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" manifest:initialisation-vector="${iv.toString("base64")}"/><manifest:start-key-generation manifest:start-key-generation-name="http://www.w3.org/2000/09/xmldsig#sha256" manifest:key-size="32"/>` +
        `<manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:key-size="32" manifest:iteration-count="1024" manifest:salt="${salt.toString("base64")}"/></manifest:encryption-data>`);
    }
  }
  target.file("META-INF/manifest.xml", `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${type}"/>${entries}</manifest:manifest>`);
  return target.generateAsync({ type: "nodebuffer" });
}

function rc4(key, data) {
  const state = Array.from({ length: 256 }, (_, index) => index);
  for (let i = 0, j = 0; i < 256; i += 1) {
    j = (j + state[i] + key[i % key.length]) & 255;
    [state[i], state[j]] = [state[j], state[i]];
  }
  let [i, j] = [0, 0];
  return Buffer.from(data.map((byte) => {
    i = (i + 1) & 255;
    j = (j + state[i]) & 255;
    [state[i], state[j]] = [state[j], state[i]];
    return byte ^ state[(state[i] + state[j]) & 255];
  }));
}

/** Locks the stream of an XLS file as Excel 97 (`old`) or Excel 2002 and later. */
export function lockXls(stream, password, { old = false } = {}) {
  const [salt, verifier, secret] = [randomBytes(16), randomBytes(16), Buffer.from(password, "utf16le")];
  let keyOf;
  if (old) {
    const start = Buffer.concat([hashOf("md5", secret).subarray(0, 5), salt]);
    const base = hashOf("md5", ...Array(16).fill(start)).subarray(0, 5);
    keyOf = (block) => hashOf("md5", base, uint32(block));
  } else {
    const base = hashOf("sha1", salt, secret);
    keyOf = (block) => hashOf("sha1", base, uint32(block)).subarray(0, 16);
  }
  const check = rc4(keyOf(0), Buffer.concat([verifier, hashOf(old ? "md5" : "sha1", verifier)]));
  const body = old
    ? Buffer.concat([Buffer.from([1, 0, 1, 0, 1, 0]), salt, check])
    : Buffer.concat([Buffer.from([1, 0, 2, 0, 2, 0]), uint32(4, 32, 4, 0, 0x6801, 0x8004, 128, 1, 0, 0, 16), salt, check.subarray(0, 16), uint32(20), check.subarray(16)]);
  const head = Buffer.alloc(4);
  head.writeUInt16LE(0x2f, 0);
  head.writeUInt16LE(body.length, 2);
  const first = 4 + stream.readUInt16LE(2);
  const plain = Buffer.concat([stream.subarray(0, first), head, body, stream.subarray(first)]);
  const open = [];
  for (let at = 0; at + 4 <= plain.length;) {
    const [kind, length] = [plain.readUInt16LE(at), plain.readUInt16LE(at + 2)];
    // The places of the sheets move by the added record.
    if (kind === 0x85) plain.writeUInt32LE(plain.readUInt32LE(at + 4) + 4 + body.length, at + 4);
    open.push([at, 4 + ([0x809, 0x2f, 0xe1].includes(kind) ? length : kind === 0x85 ? 4 : 0)]);
    at += 4 + length;
  }
  const locked = Buffer.concat(Array.from({ length: Math.ceil(plain.length / 1024) }, (_, block) =>
    rc4(keyOf(block), plain.subarray(block * 1024, (block + 1) * 1024))));
  for (const [at, length] of open) plain.copy(locked, at, at, at + length);
  const file = CFB.utils.cfb_new();
  CFB.utils.cfb_add(file, "/Workbook", locked);
  return CFB.write(file, { type: "buffer" });
}
