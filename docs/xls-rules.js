// Conditional formats of XLS files, in the form that cell-rules.js applies.
// The rules of Excel 97 are in CF records. Excel 2007 and later add what the old
// format cannot say in CF12 and CFEX records.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(
    node ? require("./binary-formula.js") : root.BinaryFormula,
    node ? require("./legacy-styles.js") : root.LegacyStyles,
  );
  if (node) module.exports = api;
  else root.XlsRules = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (BinaryFormula, LegacyStyles) {
  "use strict";

  const SIDES = ["Left", "Right", "Top", "Bottom"];
  const OPERATORS = [null, "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
  const LIMITS = { 1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula" };
  const ICON_SETS = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
    "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"];
  const MAX_RANGES = 2000;

  /** Reads one after the other, and never past the end of the record. */
  function reader(view, start, length) {
    const end = Math.min(view.byteLength, start + length);
    let at = start;
    const take = (size) => {
      if (at + size > end) throw new Error("The record is too short.");
      at += size;
      return at - size;
    };
    return {
      byte: () => view.getUint8(take(1)),
      word: () => view.getUint16(take(2), true),
      long: () => view.getUint32(take(4), true),
      signed: () => view.getInt32(take(4), true),
      double: () => view.getFloat64(take(8), true),
      skip: (size) => take(size),
      left: () => end - at,
      place: () => at,
    };
  }

  /** The look that a rule gives to a cell. Everything that the rule leaves alone is not set. */
  function readLook(from, colorOf) {
    const style = {};
    const flags = from.long();
    const more = from.word();
    const has = (bit) => Math.floor(flags / 2 ** bit) % 2 === 1;
    if (has(25)) {
      if (more & 1) from.skip(from.word() - 2);
      else from.skip(2);
    }
    if (has(26)) {
      from.skip(64);
      const height = from.signed();
      const looks = from.long();
      const weight = from.word();
      from.skip(2);
      const under = from.byte();
      from.skip(3);
      const color = from.signed();
      from.skip(4);
      const [kept, , keptUnder, keptWeight] = [from.long(), from.long(), from.long(), from.long()];
      from.skip(118 - 104);
      if (height > 0 && height / 20 >= 6 && height / 20 <= 72) style.fontSize = `${height / 20}pt`;
      if (!(kept & 2)) style.fontStyle = looks & 2 ? "italic" : "normal";
      if (!keptWeight) style.fontWeight = weight >= 600 ? "700" : "400";
      const lines = [!keptUnder && under && "underline", !(kept & 0x80) && looks & 0x80 && "line-through"].filter(Boolean);
      if (lines.length) style.textDecoration = lines.join(" ");
      if (color >= 0 && colorOf(color)) style.color = colorOf(color);
    }
    if (has(27)) from.skip(8);
    if (has(28)) {
      const first = from.long();
      const second = from.long();
      const colors = [(first >>> 16) & 127, (first >>> 23) & 127, second & 127, (second >>> 7) & 127];
      SIDES.forEach((side, index) => {
        const line = LegacyStyles.LINES[(first >>> (index * 4)) & 15];
        if (!has(10 + index) && line) style[`border${side}`] = `${line} ${colorOf(colors[index]) || "#000000"}`;
      });
    }
    if (has(29)) {
      const bits = from.long();
      const pattern = has(16) ? 1 : (bits >>> 10) & 63;
      const [front, back] = [has(17) ? null : colorOf((bits >>> 16) & 127), has(18) ? null : colorOf((bits >>> 23) & 127)];
      // The main color of a rule stands where a cell keeps its second one.
      if (pattern === 1 && (back || front)) Object.assign(style, { backgroundColor: back || front, backgroundPattern: "none" });
      else if (pattern > 1) Object.assign(style, { backgroundColor: back || "#ffffff", backgroundPattern: LegacyStyles.pattern(pattern, front || "#000000") });
    }
    if (has(30)) from.skip(2);
    return style;
  }

  /** The same with its length in front, and with exact colors after it. */
  function readLongLook(from, colorOf) {
    const size = from.long();
    if (!size) {
      from.skip(2);
      return null;
    }
    const end = from.place() + size;
    const style = readLook(from, colorOf);
    if (end - from.place() >= 8) {
      from.skip(6);
      for (let count = from.word(); count > 0 && end - from.place() >= 4; count -= 1) {
        const [kind, length] = [from.word(), from.word()];
        if (length < 4 || from.place() + length - 4 > end) break;
        const next = from.place() + length - 4;
        const side = { 7: "Top", 8: "Bottom", 9: "Left", 10: "Right" }[kind];
        if (length >= 12 && [4, 5, 7, 8, 9, 10, 13].includes(kind)) {
          const type = from.word();
          const tint = from.word();
          const value = LegacyStyles.exactColor(type, from.long(), ((tint << 16) >> 16) / 32767, colorOf);
          if (value && kind === 13) style.color = value;
          else if (value && side && style[`border${side}`]) style[`border${side}`] = style[`border${side}`].replace(/#\w+$/, value);
          else if (value && kind === 5 && (!style.backgroundPattern || style.backgroundPattern === "none"))
            Object.assign(style, { backgroundColor: value, backgroundPattern: "none" });
        }
        from.skip(next - from.place());
      }
    }
    from.skip(end - from.place());
    return style;
  }

  function readRanges(from) {
    from.skip(8);
    const ranges = [];
    for (let count = Math.min(MAX_RANGES, from.word()); count > 0 && from.left() >= 8; count -= 1) {
      const [top, bottom, left, right] = [from.word(), from.word(), from.word(), from.word()];
      ranges.push({ s: { r: top, c: left }, e: { r: bottom, c: right } });
    }
    return ranges;
  }

  // Kinds of rules that the old formula of a rule only imitates.
  function applyTemplate(rule, template, parameters, filter) {
    if (template === 5 && filter)
      Object.assign(rule, { type: "top10", bottom: !(filter.flags & 1), percent: Boolean(filter.flags & 2), rank: filter.rank });
    else if (template === 7) rule.type = "uniqueValues";
    else if (template === 27) rule.type = "duplicateValues";
    else if ([25, 26, 29, 30].includes(template))
      Object.assign(rule, { type: "aboveAverage", below: template === 26 || template === 30, orEqual: template >= 29, deviations: parameters[0] || 0 });
    else if (template === 8) rule.type = ["containsText", "notContainsText", "beginsWith", "endsWith"][parameters[0]] || "expression";
    else if (template >= 9 && template <= 12) rule.type = ["containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors"][template - 9];
    return rule;
  }

  const wordsOf = (from) => Array.from({ length: 8 }, () => from.word());

  function readShape(from, kind, formula, colorOf) {
    const color = () => {
      const [type, value, tint] = [from.long(), from.long(), from.double()];
      return LegacyStyles.exactColor(type, value, tint, colorOf);
    };
    const limit = () => {
      const type = from.byte();
      const size = from.word();
      const value = size ? formula(size) : null;
      return { type: LIMITS[type], value: !size && type !== 2 && type !== 3 ? from.double() : value, above: false };
    };
    if (kind === 3) {
      from.skip(3);
      const [points, stops] = [from.byte(), from.byte()];
      from.skip(1);
      const limits = Array.from({ length: Math.min(3, points) }, () => {
        const found = limit();
        from.skip(8);
        return found;
      });
      const colors = Array.from({ length: Math.min(3, stops) }, () => {
        from.skip(8);
        return color();
      });
      return colors.includes(null) ? null : { type: "colorScale", limits, colors };
    }
    if (kind === 4) {
      from.skip(3);
      const [flags, shortest, longest] = [from.byte(), from.byte(), from.byte()];
      const bar = { color: color() || "#638ec6", shortest, longest, toLeft: Boolean(flags & 1), onlyBar: Boolean(flags & 2) };
      return { type: "dataBar", limits: [limit(), limit()], bar };
    }
    from.skip(3);
    const [states, set, flags] = [from.byte(), from.byte(), from.byte()];
    const limits = Array.from({ length: Math.min(5, states) }, () => {
      const found = limit();
      found.above = !from.byte();
      from.skip(4);
      return found;
    });
    return { type: "iconSet", limits, icons: { set: ICON_SETS[set], onlyIcon: Boolean(flags & 1), reverse: Boolean(flags & 4) } };
  }

  /**
   * Collects the rules of one sheet. Call `add` with every record of the sheet.
   * `context` has colorOf, sheetOf, and nameOf.
   */
  function collector(data, view, context) {
    const { colorOf } = context;
    const groups = new Map();
    const rules = [];
    let group = null;

    const formulaAt = (from, origin) => (size) => {
      const at = from.skip(size);
      return size ? BinaryFormula.read(data, at, size, { origin, sheetOf: context.sheetOf, nameOf: context.nameOf }) : null;
    };

    function start(from, newer) {
      if (newer) from.skip(12);
      from.skip(2);
      const id = from.word() >>> 1;
      const ranges = readRanges(from);
      const origin = { r: Math.min(...ranges.map((range) => range.s.r)), c: Math.min(...ranges.map((range) => range.s.c)) };
      group = { id, ranges, origin, rules: [] };
      if (!newer) groups.set(id, group);
    }

    function base(kind, operator, formulas, style) {
      return {
        type: kind === 1 ? "cellIs" : "expression", operator: OPERATORS[operator] || null, formulas, style,
        ranges: group.ranges, priority: 1000 + rules.length,
      };
    }

    function old(from) {
      const [kind, operator, first, second] = [from.byte(), from.byte(), from.word(), from.word()];
      const formula = formulaAt(from, group.origin);
      const style = readLook(from, colorOf);
      // In old files the first rule that fits ends the search.
      const rule = { ...base(kind, operator, [formula(first), formula(second)], style), stopIfTrue: true };
      group.rules.push(rule);
      rules.push(rule);
    }

    function newer(from) {
      from.skip(12);
      const [kind, operator, first, second] = [from.byte(), from.byte(), from.word(), from.word()];
      const style = readLongLook(from, colorOf);
      const formula = formulaAt(from, group.origin);
      const rule = base(kind, operator, [formula(first), formula(second)], style);
      const active = from.word();
      from.skip(active);
      const flags = from.byte();
      rule.stopIfTrue = Boolean(flags & 2);
      rule.priority = from.word();
      const template = from.word();
      from.skip(1);
      const parameters = wordsOf(from);
      if (kind === 3 || kind === 4 || kind === 6) {
        const shape = readShape(from, kind, formula, colorOf);
        if (!shape || shape.limits.length < 2 || shape.limits.some((limit) => !limit.type)) return;
        Object.assign(rule, shape);
      } else {
        let filter = null;
        if (kind === 5) {
          from.skip(3);
          filter = { flags: from.byte(), rank: from.word() };
        }
        if (!style && !rule.stopIfTrue) return;
        applyTemplate(rule, template, parameters, filter);
      }
      rules.push(rule);
    }

    // Says more about a rule that an old record already gave.
    function extend(from) {
      from.skip(12);
      const isNew = from.long();
      const known = groups.get(from.word());
      if (isNew || !known) return;
      const rule = known.rules[from.word()];
      from.skip(1);
      const template = from.byte();
      const priority = from.word();
      const flags = from.byte();
      if (!rule) return;
      rule.priority = priority;
      rule.stopIfTrue = Boolean(flags & 2);
      if (from.byte()) rule.style = readLongLook(from, colorOf) || rule.style;
      from.skip(1);
      const parameters = wordsOf(from);
      if (template !== 5) applyTemplate(rule, template, parameters, null);
    }

    const readers = new Map([[0x1b0, start], [0x1b1, old], [0x879, (from) => start(from, true)], [0x87a, newer], [0x87b, extend]]);
    return {
      rules,
      add(op, at, length) {
        const run = readers.get(op);
        if (!run) return;
        try {
          if (op === 0x1b1 || op === 0x87a ? group : true) run(reader(view, at, length));
        } catch {
          // A record that ends too early gives no rule.
          if (op === 0x1b0 || op === 0x879) group = null;
        }
      },
    };
  }

  return { collector, reader };
});
