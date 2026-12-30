// Hands the cells of large sheets from the worker to the page in a few long lists. The browser
// copies those at once, while it needs seconds to copy a million cells one by one.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.CellPack = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const FEW = 2000;
  const PAUSE_EVERY = 60000;
  // No cell can hold this sign in a file, and one that does is handed over as it is.
  const BETWEEN = "\u0000";
  const TYPES = ["n", "s", "z", "b", "e", "str"];
  const OWN = TYPES.length;
  // What the text of a cell is made of.
  const [HAS_VALUE, SAME_TEXT, HAS_TEXT, HAS_FORMULA, HAS_FORMAT, HAS_FILL, PLAIN_RICH] = [1, 2, 4, 8, 16, 32, 64];
  const KNOWN = new Set(["t", "v", "w", "f", "z", "s", "r"]);

  const rich = (text) => `<t>${text}</t>`;

  const names = [];

  function columnName(index) {
    if (!names[index]) {
      let name = "";
      for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
      names[index] = name;
    }
    return names[index];
  }

  function placeOf(key) {
    let [c, at] = [0, 0];
    for (let code = key.charCodeAt(0); code > 64; code = key.charCodeAt(at += 1)) c = c * 26 + code - 64;
    return [Number(key.slice(at)) - 1, c - 1];
  }

  /** Whether a cell is made only of the parts that the lists can hold. */
  function fits(cell, type) {
    const { v, w, f, z, r } = cell;
    if (type < 0 || (v !== undefined && typeof v !== (type === 1 || type === 5 ? "string" : "number"))) return false;
    if ((w !== undefined && typeof w !== "string") || (f !== undefined && typeof f !== "string") || (z !== undefined && typeof z !== "string")) return false;
    if (r !== undefined && (typeof v !== "string" || r !== rich(v))) return false;
    for (const name in cell) if (!KNOWN.has(name)) return false;
    return !((typeof v === "string" && v.includes(BETWEEN)) || (w !== undefined && w !== v && w.includes(BETWEEN)) || (f !== undefined && f.includes(BETWEEN)));
  }

  /** Puts `count` cells into lists, which `finish` adds to a sheet without cells. */
  function packer(count) {
    const pack = {
      rows: new Int32Array(count), cols: new Int32Array(count), types: new Uint8Array(count), has: new Uint8Array(count),
      numbers: new Float64Array(count), looks: new Uint16Array(count), known: [], own: [], texts: "",
    };
    const texts = [];
    const looks = new Map();
    let fills = new Map();
    let place = 0;

    /** The number of a format and a fill, or -1 when there are too many. */
    function lookOf(z, s) {
      let fill = "";
      if (s !== undefined) {
        fill = fills.get(s);
        if (fill === undefined) {
          fill = JSON.stringify(s);
          // Many cells share one object, but not all files are read so.
          if (fills.size > 5000) fills = new Map();
          fills.set(s, fill);
        }
      }
      let own = looks.get(z);
      if (!own) looks.set(z, own = new Map());
      let look = own.get(fill);
      if (look === undefined) {
        look = pack.known.length;
        if (look > 65535) return -1;
        own.set(fill, look);
        pack.known.push({ z, s });
      }
      return look;
    }

    function add(r, c, cell) {
      const index = place;
      place += 1;
      pack.rows[index] = r;
      pack.cols[index] = c;
      const { v, w, f, z, s } = cell;
      const type = TYPES.indexOf(cell.t);
      const look = !fits(cell, type) ? -1 : z === undefined && s === undefined ? 0 : lookOf(z, s);
      if (look < 0) {
        pack.types[index] = OWN;
        pack.own.push(cell);
        return;
      }
      pack.types[index] = type;
      pack.looks[index] = look;
      let has = 0;
      if (v !== undefined) {
        has |= HAS_VALUE;
        if (typeof v === "number") pack.numbers[index] = v;
        else texts.push(v);
      }
      if (w !== undefined) {
        if (w === v || (typeof v === "number" && w === String(v))) has |= SAME_TEXT;
        else {
          has |= HAS_TEXT;
          texts.push(w);
        }
      }
      if (f !== undefined) {
        has |= HAS_FORMULA;
        texts.push(f);
      }
      if (z !== undefined) has |= HAS_FORMAT;
      if (s !== undefined) has |= HAS_FILL;
      if (cell.r !== undefined) has |= PLAIN_RICH;
      pack.has[index] = has;
    }

    function finish(sheet) {
      pack.texts = texts.join(BETWEEN);
      return { ...sheet, "!pack": pack };
    }

    return { add, finish };
  }

  const isPart = (key) => key[0] === "!";
  const partsOf = (sheet) => Object.fromEntries(Object.entries(sheet).filter(([key]) => isPart(key)));

  function packSheet(sheet) {
    const keys = Object.keys(sheet).filter((key) => !isPart(key));
    if (sheet["!pack"] || keys.length < FEW) return sheet;
    const { add, finish } = packer(keys.length);
    for (const key of keys) add(...placeOf(key), sheet[key]);
    return finish(partsOf(sheet));
  }

  /**
   * Makes one packed sheet of `old`, which SheetJS read, and the cells that `cellAt(index)` gives
   * for the places in `rows` and `cols`, which go row by row like those of SheetJS.
   */
  function merge(old, rows, cols, cellAt, area, utils) {
    const rest = Object.keys(old).filter((key) => !isPart(key));
    const { add, finish } = packer(rows.length + rest.length);
    let next = 0;
    let waiting = rest.length ? placeOf(rest[0]) : null;
    const addRest = () => {
      add(...waiting, old[rest[next]]);
      next += 1;
      waiting = next < rest.length ? placeOf(rest[next]) : null;
    };
    for (let index = 0; index < rows.length; index += 1) {
      while (waiting && (waiting[0] < rows[index] || (waiting[0] === rows[index] && waiting[1] < cols[index]))) addRest();
      add(rows[index], cols[index], cellAt(index));
    }
    while (waiting) addRest();
    const sheet = finish(partsOf(old));
    const { s, e } = area;
    // Without other cells, SheetJS knows only an area that the file states, which may be too large.
    const known = (rest.length || !area.exact) && old["!ref"] ? utils.decode_range(old["!ref"]) : area;
    sheet["!ref"] = utils.encode_range({
      s: { r: Math.min(s.r, known.s.r), c: Math.min(s.c, known.s.c) }, e: { r: Math.max(e.r, known.e.r), c: Math.max(e.c, known.e.c) },
    });
    return sheet;
  }

  /** Packs the large sheets of a workbook. Gives the lists to hand over without a copy. */
  function pack(workbook) {
    const lists = [];
    for (const name of Object.keys(workbook.Sheets || {})) {
      const sheet = packSheet(workbook.Sheets[name]);
      workbook.Sheets[name] = sheet;
      const packed = sheet["!pack"];
      if (packed) for (const part of Object.values(packed)) if (ArrayBuffer.isView(part)) lists.push(part.buffer);
    }
    return lists;
  }

  /**
   * Makes the sheets of a packed workbook again, in place. `remember` gets each sheet with the
   * places of its cells, and `pause` lets the page breathe between two parts of the work.
   */
  async function unpack(workbook, { remember = () => {}, pause = async () => {} } = {}) {
    for (const name of Object.keys(workbook.Sheets || {})) {
      const packed = workbook.Sheets[name]?.["!pack"];
      if (!packed) continue;
      const { rows, cols, types, has: marks, numbers, looks, known, own } = packed;
      const texts = packed.texts.split(BETWEEN);
      const sheet = {};
      const keys = Array(rows.length);
      const cells = Array(rows.length);
      let [next, nextOwn] = [0, 0];
      for (let index = 0; index < rows.length; index += 1) {
        if (index && index % PAUSE_EVERY === 0) await pause();
        const key = columnName(cols[index]) + (rows[index] + 1);
        const type = types[index];
        keys[index] = key;
        if (type === OWN) {
          sheet[key] = cells[index] = own[nextOwn];
          nextOwn += 1;
          continue;
        }
        const has = marks[index];
        const cell = { t: TYPES[type] };
        if (has & HAS_VALUE) {
          if (type === 1 || type === 5) {
            cell.v = texts[next];
            next += 1;
          } else cell.v = numbers[index];
        }
        if (has & SAME_TEXT) cell.w = String(cell.v);
        else if (has & HAS_TEXT) {
          cell.w = texts[next];
          next += 1;
        }
        if (has & HAS_FORMULA) {
          cell.f = texts[next];
          next += 1;
        }
        const look = known[looks[index]];
        if (has & HAS_FORMAT) cell.z = look.z;
        if (has & HAS_FILL) cell.s = look.s;
        if (has & PLAIN_RICH) cell.r = rich(cell.v);
        sheet[key] = cells[index] = cell;
      }
      for (const [key, part] of Object.entries(workbook.Sheets[name])) if (key !== "!pack") sheet[key] = part;
      workbook.Sheets[name] = sheet;
      remember(sheet, { rows, cols, keys, cells });
    }
    return workbook;
  }

  return { pack, unpack, merge, columnName };
});
