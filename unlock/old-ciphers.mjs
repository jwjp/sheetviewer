// The block ciphers of old protected files: Blowfish in ODS files from before 2010, and DES, Triple DES,
// and RC2 where a company told Office to use them. They are too weak to protect anything new.

const BLOCK = 8;

/** The first `count` words of the fraction of pi, from which Blowfish takes its tables. */
function wordsOfPi(count) {
  const bits = BigInt(count * 32 + 64);
  const one = 1n << bits;
  // 16 atan(1/5) - 4 atan(1/239)
  const arcOf = (part) => {
    let [power, sum, sign] = [one / part, 0n, 1n];
    for (let odd = 1n; power; odd += 2n, sign = -sign, power /= part * part) sum += (sign * power) / odd;
    return sum;
  };
  const fraction = ((16n * arcOf(5n) - 4n * arcOf(239n)) - 3n * one) >> 64n;
  const text = fraction.toString(16).padStart(count * 8, "0");
  return Uint32Array.from({ length: count }, (_, index) => Number.parseInt(text.slice(index * 8, index * 8 + 8), 16));
}

let pi = null;

/** Returns what turns one block of eight bytes, given as two words, into another. */
export function blowfish(key) {
  pi ??= wordsOfPi(18 + 4 * 256);
  const [keys, boxes] = [pi.slice(0, 18), pi.slice(18)];
  const mix = (word) => ((((boxes[word >>> 24] + boxes[256 + ((word >>> 16) & 255)]) ^ boxes[512 + ((word >>> 8) & 255)]) >>> 0) + boxes[768 + (word & 255)]) >>> 0;
  const encrypt = (left, right) => {
    let [a, b] = [left, right];
    for (let round = 0; round < 16; round += 1) {
      a = (a ^ keys[round]) >>> 0;
      b = (b ^ mix(a)) >>> 0;
      [a, b] = [b, a];
    }
    return [(b ^ keys[17]) >>> 0, (a ^ keys[16]) >>> 0];
  };
  for (let index = 0, at = 0; index < 18; index += 1) {
    let word = 0;
    for (let step = 0; step < 4; step += 1, at += 1) word = ((word << 8) | key[at % key.length]) >>> 0;
    keys[index] ^= word;
  }
  let pair = [0, 0];
  for (const table of [keys, boxes]) {
    for (let index = 0; index < table.length; index += 2) {
      pair = encrypt(...pair);
      [table[index], table[index + 1]] = pair;
    }
  }
  return encrypt;
}

/** Undoes the CFB mode with blocks of eight bytes, which leaves the length as it is. */
export function openCfb(encrypt, iv, data) {
  const out = new Uint8Array(data.length);
  const from = new DataView(data.buffer, data.byteOffset, data.length);
  const start = new DataView(iv.buffer, iv.byteOffset, iv.length);
  let last = [start.getUint32(0), start.getUint32(4)];
  for (let at = 0; at < data.length; at += BLOCK) {
    const [left, right] = encrypt(...last);
    for (let step = 0; step < Math.min(BLOCK, data.length - at); step += 1)
      out[at + step] = data[at + step] ^ (step < 4 ? left >>> (24 - step * 8) : right >>> (56 - step * 8));
    if (at + BLOCK <= data.length) last = [from.getUint32(at), from.getUint32(at + 4)];
  }
  return out;
}

// ---- DES ----

const table = (text) => text.trim().split(/\s+/).map(Number);
const FIRST = table("58 50 42 34 26 18 10 2 60 52 44 36 28 20 12 4 62 54 46 38 30 22 14 6 64 56 48 40 32 24 16 8 57 49 41 33 25 17 9 1 59 51 43 35 27 19 11 3 61 53 45 37 29 21 13 5 63 55 47 39 31 23 15 7");
const LAST = FIRST.map((_, index) => FIRST.indexOf(index + 1) + 1);
const SPREAD = table("16 7 20 21 29 12 28 17 1 15 23 26 5 18 31 10 2 8 24 14 32 27 3 9 19 13 30 6 22 11 4 25");
const PICK = table("57 49 41 33 25 17 9 1 58 50 42 34 26 18 10 2 59 51 43 35 27 19 11 3 60 52 44 36 63 55 47 39 31 23 15 7 62 54 46 38 30 22 14 6 61 53 45 37 29 21 13 5 28 20 12 4");
const ROUND = table("14 17 11 24 1 5 3 28 15 6 21 10 23 19 12 4 26 8 16 7 27 20 13 2 41 52 31 37 47 55 30 40 51 45 33 48 44 49 39 56 34 53 46 42 50 36 29 32");
const TURNS = table("1 1 2 2 2 2 2 2 1 2 2 2 2 2 2 1");
// Eight boxes of four rows with sixteen digits each.
const BOXES = `e4d12fb83a6c5907 0f74e2d1a6cb9538 41e8d62bfc973a50 fc8249175b3ea06d
  f18e6b34972dc05a 3d47f28ec01a69b5 0e7ba4d158c6932f d8a13f42b67c05e9
  a09e63f51dc7b428 d709346a285ecbf1 d6498f30b12c5ae7 1ad069874fe3b52c
  7de3069a1285bc4f d8b56f03472c1ae9 a690cb7df13e5284 3f06a1d8945bc72e
  2c417ab6853fd0e9 eb2c47d150fa3986 421bad78f9c5630e b8c71e2d6f09a453
  c1af92680d34e75b af427c9561de0b38 9ef528c3704a1db6 432c95fabe17608d
  4b2ef08d3c975a61 d0b7491ae35c2f86 14bdc37eaf680592 6bd814a7950fe23c
  d2846fb1a93e50c7 1fd8a374c56b0e92 7b419ce206adf358 21e74a8dfc90356b`.trim().split(/\s+/).map((row) => Array.from(row, (sign) => Number.parseInt(sign, 16)));

/** The bits of two words with `size` bits each in another order, again as two words. */
function reorder(high, low, order, size) {
  const halves = [0, 0];
  order.forEach((place, index) => {
    const bit = (place <= size ? high >>> (size - place) : low >>> (2 * size - place)) & 1;
    const half = index < order.length / 2 ? 0 : 1;
    halves[half] = (halves[half] << 1) | bit;
  });
  return halves.map((half) => half >>> 0);
}

// What a box and the order after it make of six bits.
const MIXED = Array.from({ length: 8 }, (_, box) => Uint32Array.from({ length: 64 }, (_, bits) => {
  const value = BOXES[box * 4 + (((bits >> 4) & 2) | (bits & 1))][(bits >> 1) & 15];
  const [left, right] = reorder((value << (28 - box * 4)) >>> 0, 0, SPREAD, 32);
  return ((left << 16) | right) >>> 0;
}));

/** DES with one key, in both directions, for blocks given as two words. */
function oneDes(key) {
  const view = new DataView(key.buffer, key.byteOffset, BLOCK);
  let halves = reorder(view.getUint32(0), view.getUint32(4), PICK, 32);
  const keys = TURNS.map((count) => {
    halves = halves.map((half) => ((half << count) | (half >>> (28 - count))) & 0xfffffff);
    const words = reorder(...halves, ROUND, 28);
    return Array.from({ length: 8 }, (_, box) => (words[box >> 2] >>> (18 - (box % 4) * 6)) & 63);
  });
  const run = (order) => (high, low) => {
    let [a, b] = reorder(high, low, FIRST, 32);
    for (const parts of order) {
      let mixed = 0;
      // Each box takes four bits and one on either side.
      for (let box = 0; box < 8; box += 1) {
        const turn = (box * 4 + 5) % 32;
        mixed ^= MIXED[box][(((b << turn) | (b >>> (32 - turn))) & 63) ^ parts[box]];
      }
      [a, b] = [b, (a ^ mixed) >>> 0];
    }
    return reorder(b, a, LAST, 32);
  };
  return { back: run(keys.slice().reverse()), forth: run(keys) };
}

/** Returns what undoes DES, or Triple DES when the key is longer. */
export function des(key) {
  const parts = Array.from({ length: Math.floor(key.length / BLOCK) }, (_, index) => oneDes(key.slice(index * BLOCK, (index + 1) * BLOCK)));
  if (parts.length === 1) return parts[0].back;
  // Triple DES with a key of two parts takes the first one again.
  const [one, two, three = one] = parts;
  return (high, low) => one.back(...two.forth(...three.back(high, low)));
}

// ---- RC2 ----

const SHUFFLED = `d978f9c419ddb5ed28e9fd794aa0d89dc67e37832b76538e624c6488448bfba2179a59f587b34f1361456d8d09817d32bd8f40eb86b77b0bf09521225c6b4e82
  54d66593ce60b21c7356c014a78cf1dc1275ca1f3bbee4d1423dd430a33cb6266fbf0eda4669075727f21d9bbc944303f811c7f690ef3ee706c3d52fc8661ed7
  08e8eade8052eef784aa72ac354d6a2a961ad2715a1549744b9fd05e0418a4ecc2e0416e0f51cbcc2491af50a1f47039997c3a8523b8b47afc02365b25559731
  2d5dfa98e38a92ae05df2910676cbac9d300e6cfe19ea82c6316013f58e289a90d38341bab33ffb0bb480c5fb9b1cd2ec5f3db47e5a59c770aa62068fe7fc1ad`
  .match(/[0-9a-f]{2}/g).map((pair) => Number.parseInt(pair, 16));

/** Returns what undoes RC2 with as many bits as the key has. */
export function rc2(key) {
  const long = new Uint8Array(128);
  long.set(key);
  for (let at = key.length; at < 128; at += 1) long[at] = SHUFFLED[(long[at - 1] + long[at - key.length]) & 255];
  long[128 - key.length] = SHUFFLED[long[128 - key.length]];
  for (let at = 127 - key.length; at >= 0; at -= 1) long[at] = SHUFFLED[long[at + 1] ^ long[at + key.length]];
  const keys = new Uint16Array(long.buffer);
  const TURN = [1, 2, 3, 5];
  return (high, low) => {
    const swapped = (word) => ((word & 255) << 8) | (word >>> 8);
    const words = Uint16Array.of(...[high >>> 16, high & 0xffff, low >>> 16, low & 0xffff].map(swapped));
    let at = 63;
    const mix = () => {
      for (let index = 3; index >= 0; index -= 1, at -= 1) {
        const [one, two, three] = [1, 2, 3].map((back) => words[(index + 4 - back) % 4]);
        const turned = (words[index] >>> TURN[index]) | (words[index] << (16 - TURN[index]));
        words[index] = turned - keys[at] - (one & two) - (~one & three);
      }
    };
    const mash = () => {
      for (let index = 3; index >= 0; index -= 1) words[index] -= keys[words[(index + 3) % 4] & 63];
    };
    for (const rounds of [5, 6, 5]) {
      if (rounds !== 5 || at !== 63) mash();
      for (let round = 0; round < rounds; round += 1) mix();
    }
    const [a, b, c, d] = Array.from(words, swapped);
    return [((a << 16) | b) >>> 0, ((c << 16) | d) >>> 0];
  };
}

/** Undoes the CBC mode with blocks of eight bytes. */
export function openCbc(decrypt, iv, data) {
  const out = new Uint8Array(data.length);
  const [from, to] = [data, out].map((part) => new DataView(part.buffer, part.byteOffset, part.length));
  const start = new DataView(iv.buffer, iv.byteOffset, BLOCK);
  let last = [start.getUint32(0), start.getUint32(4)];
  for (let at = 0; at + BLOCK <= data.length; at += BLOCK) {
    const block = [from.getUint32(at), from.getUint32(at + 4)];
    decrypt(...block).forEach((word, index) => to.setUint32(at + index * 4, (word ^ last[index]) >>> 0));
    last = block;
  }
  return out;
}
