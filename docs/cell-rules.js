// Conditional formats: decides which rule applies to a cell and what it changes.
// cell-styles.js, legacy-styles.js, and binary-parts.js read the rules of the file formats.
// Loaded as a classic script in the browser and as CommonJS from node:test.
//
// A rule has a type, a priority, the ranges it covers, and, depending on the type:
//   formulas, operator, text, style       for rules that change the look of a cell
//   rank, percent, bottom                 for the highest and lowest values
//   below, orEqual, deviations            for values around the average
//   limits: [{ type, value, above }]      for color scales, data bars, and icon sets
//   colors | bar | icons                  for the same three
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.CellRules = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const [RED, AMBER, GREEN, GRAY, BLACK, BLUE] = ["#d34c46", "#dd9b23", "#248651", "#7f8a90", "#3b4448", "#4a7fc1"];
  const each = (signs, colors) => Array.from(signs, (sign, index) => [sign, typeof colors === "string" ? colors : colors[index]]);
  // From the lowest value to the highest.
  const ICONS = {
    "3Arrows": each("▼▶▲", [RED, AMBER, GREEN]),
    "3ArrowsGray": each("▼▶▲", GRAY),
    "3Flags": each("⚑⚑⚑", [RED, AMBER, GREEN]),
    "3TrafficLights1": each("⬤⬤⬤", [RED, AMBER, GREEN]),
    "3TrafficLights2": each("⬤⬤⬤", [RED, AMBER, GREEN]),
    "3Signs": each("◆▲⬤", [RED, AMBER, GREEN]),
    "3Symbols": each("✖!✔", [RED, AMBER, GREEN]),
    "3Symbols2": each("✖!✔", [RED, AMBER, GREEN]),
    "3Stars": each("☆★★", [GRAY, "#e8cd86", AMBER]),
    "3Triangles": each("▼▬▲", [RED, AMBER, GREEN]),
    "4Arrows": each("▼↘↗▲", [RED, AMBER, AMBER, GREEN]),
    "4ArrowsGray": each("▼↘↗▲", GRAY),
    "4RedToBlack": each("⬤⬤⬤⬤", [BLACK, GRAY, "#e8a5a2", RED]),
    "4Rating": each("▂▄▆█", BLUE),
    "4TrafficLights": each("⬤⬤⬤⬤", [BLACK, RED, AMBER, GREEN]),
    "5Arrows": each("▼↘▶↗▲", [RED, AMBER, AMBER, AMBER, GREEN]),
    "5ArrowsGray": each("▼↘▶↗▲", GRAY),
    "5Rating": each("▁▂▄▆█", BLUE),
    "5Quarters": each("○◔◑◕●", BLACK),
    "5Boxes": each("□▖▌▙■", BLUE),
  };

  const covers = (range, r, c) => r >= range.s.r && r <= range.e.r && c >= range.s.c && c <= range.e.c;

  function mix(first, second, fraction) {
    const amount = Math.max(0, Math.min(1, fraction));
    return `#${[1, 3, 5].map((start) => Math.round(
      parseInt(first.slice(start, start + 2), 16) * (1 - amount) + parseInt(second.slice(start, start + 2), 16) * amount,
    ).toString(16).padStart(2, "0")).join("")}`;
  }

  const isEmpty = (value) => value == null || value === "";

  /**
   * `calc` comes from formula-calc.js, made for the saved values. `eachValue` calls
   * its argument with the row, column, and value of every filled cell of the sheet.
   */
  function create({ rules, sheet, calc, eachValue }) {
    const isError = (value) => calc.isError(value);
    let filled = null;

    /** Every value under a rule, read once. */
    function valuesOf(rule) {
      if (!filled) {
        filled = [];
        eachValue((r, c, value) => {
          if (!isEmpty(value)) filled.push({ r, c, value });
        });
      }
      return filled.filter(({ r, c }) => rule.ranges.some((range) => covers(range, r, c))).map((entry) => entry.value);
    }

    // The formulas are written for the first cell under the rule.
    function originOf(rule) {
      rule.origin ||= {
        r: Math.min(...rule.ranges.map((range) => range.s.r)),
        c: Math.min(...rule.ranges.map((range) => range.s.c)),
      };
      return rule.origin;
    }

    const answer = (rule, index, r, c) => {
      const formula = rule.formulas?.[index];
      return formula == null || formula === "" ? undefined : calc.rule(formula, sheet, originOf(rule), r, c);
    };

    function numbersOf(rule) {
      rule.numbers ||= valuesOf(rule).filter((value) => typeof value === "number").sort((a, b) => a - b);
      return rule.numbers;
    }

    function limitOf(limit, numbers, rule) {
      const [low, high] = [numbers[0], numbers.at(-1)];
      const { type } = limit;
      if (type === "min") return low;
      if (type === "max") return high;
      if (type === "autoMin") return Math.min(0, low);
      if (type === "autoMax") return Math.max(0, high);
      const { r, c } = originOf(rule);
      const value = String(limit.value ?? "").trim() === "" ? 0
        : Number.isFinite(Number(limit.value)) ? Number(limit.value) : calc.rule(limit.value, sheet, originOf(rule), r, c);
      if (typeof value !== "number") return null;
      if (type === "percent") return low + (high - low) * value / 100;
      if (type === "percentile") {
        const place = (numbers.length - 1) * Math.max(0, Math.min(100, value)) / 100;
        const before = Math.floor(place);
        return numbers[before] + ((numbers[before + 1] ?? numbers[before]) - numbers[before]) * (place - before);
      }
      return value;
    }

    function limitsOf(rule) {
      if (rule.bounds === undefined) {
        const numbers = numbersOf(rule);
        const found = numbers.length ? rule.limits.map((limit) => limitOf(limit, numbers, rule)) : [];
        // A limit that cannot be calculated leaves the cells as they are.
        rule.bounds = found.length >= 2 && !found.includes(null) ? found : null;
      }
      return rule.bounds;
    }

    function scale(rule, value) {
      const points = limitsOf(rule);
      if (!points || points.length > rule.colors.length) return null;
      let upper = points.findIndex((point) => value <= point);
      if (upper < 1) upper = upper < 0 ? points.length - 1 : 1;
      const [low, high] = [points[upper - 1], points[upper]];
      const fraction = high === low ? (value > low ? 1 : 0) : (value - low) / (high - low);
      return { backgroundColor: mix(rule.colors[upper - 1], rule.colors[upper], fraction), backgroundPattern: "none" };
    }

    function dataBar(rule, value) {
      const bounds = limitsOf(rule);
      if (!bounds) return null;
      const [low, high] = [Math.min(...bounds), Math.max(...bounds)];
      const { color, negative, axis, shortest = 0, longest = 100, onlyBar, toLeft } = rule.bar;
      const share = (number) => (high === low ? 1 : Math.max(0, Math.min(1, (number - low) / (high - low))));
      // Bars of negative values go the other way from zero.
      const zero = axis && low < 0 ? share(0) * 100 : 0;
      const end = zero ? share(value) * 100 : shortest + (longest - shortest) * share(value);
      const [from, to] = [Math.min(zero, end), Math.max(zero, end)].map((part) => Math.round(part * 10) / 10);
      const shade = `${value < 0 && negative ? negative : color}88`;
      return {
        backgroundBar: `linear-gradient(${toLeft ? 270 : 90}deg, transparent ${from}%, ${shade} ${from}% ${to}%, transparent ${to}%)`,
        ...(onlyBar ? { hideValue: true } : {}),
      };
    }

    function icon(rule, value) {
      const bounds = limitsOf(rule);
      if (!bounds) return null;
      let rank = 0;
      bounds.forEach((bound, index) => {
        if (index && (rule.limits[index].above ? value > bound : value >= bound)) rank = index;
      });
      const { set, reverse, own, onlyIcon } = rule.icons;
      const signs = ICONS[set] || ICONS[`${bounds.length}Arrows`] || ICONS["3Arrows"];
      const chosen = own?.[rank];
      const [sign, color] = chosen ? ICONS[chosen.set]?.[chosen.index] || ["", ""]
        : signs[Math.min(reverse ? bounds.length - 1 - rank : rank, signs.length - 1)];
      return { ...(sign ? { icon: sign, iconColor: color } : {}), hideValue: Boolean(onlyIcon) };
    }

    function compares(rule, value, r, c) {
      const [first, second] = [answer(rule, 0, r, c), answer(rule, 1, r, c)];
      if (first === undefined || isError(first) || isError(value)) return false;
      const order = (other) => calc.order(value, other);
      switch (rule.operator) {
        case "equal": return order(first) === 0;
        case "notEqual": return order(first) !== 0;
        case "greaterThan": return order(first) > 0;
        case "lessThan": return order(first) < 0;
        case "greaterThanOrEqual": return order(first) >= 0;
        case "lessThanOrEqual": return order(first) <= 0;
        case "between":
        case "notBetween": {
          if (second === undefined || isError(second)) return false;
          const [low, high] = calc.order(first, second) <= 0 ? [first, second] : [second, first];
          const inside = order(low) >= 0 && order(high) <= 0;
          return inside === (rule.operator === "between");
        }
        default: return false;
      }
    }

    function ranked(rule, value) {
      if (typeof value !== "number") return false;
      const numbers = numbersOf(rule);
      const count = Math.max(1, rule.percent ? Math.floor(numbers.length * rule.rank / 100) : rule.rank);
      if (count >= numbers.length) return true;
      return rule.bottom ? value <= numbers[count - 1] : value >= numbers[numbers.length - count];
    }

    function aroundAverage(rule, value) {
      const numbers = numbersOf(rule);
      if (typeof value !== "number" || !numbers.length) return false;
      if (rule.average === undefined) {
        const mean = numbers.reduce((sum, number) => sum + number, 0) / numbers.length;
        const spread = Math.sqrt(numbers.reduce((sum, number) => sum + (number - mean) ** 2, 0) / numbers.length);
        rule.average = mean + (rule.below ? -1 : 1) * (rule.deviations || 0) * spread;
      }
      if (rule.orEqual && value === rule.average) return true;
      return rule.below ? value < rule.average : value > rule.average;
    }

    function repeats(rule, value) {
      if (isEmpty(value) || isError(value)) return false;
      const keyOf = (item) => `${typeof item} ${typeof item === "string" ? item.toLocaleLowerCase() : item}`;
      if (!rule.counts) {
        rule.counts = new Map();
        for (const item of valuesOf(rule)) rule.counts.set(keyOf(item), (rule.counts.get(keyOf(item)) || 0) + 1);
      }
      return rule.counts.get(keyOf(value)) > 1;
    }

    const TEXTS = {
      containsText: (text, wanted) => text.includes(wanted),
      notContainsText: (text, wanted) => !text.includes(wanted),
      beginsWith: (text, wanted) => text.startsWith(wanted),
      endsWith: (text, wanted) => text.endsWith(wanted),
    };

    function applies(rule, value, r, c) {
      if (Object.hasOwn(TEXTS, rule.type)) {
        const formula = answer(rule, 0, r, c);
        if (typeof formula === "boolean") return formula;
        if (!rule.text || isError(value)) return false;
        return TEXTS[rule.type](String(value ?? "").toLocaleLowerCase(), rule.text.toLocaleLowerCase());
      }
      switch (rule.type) {
        case "expression":
        case "timePeriod": {
          const result = answer(rule, 0, r, c);
          return typeof result === "boolean" ? result : typeof result === "number" && result !== 0;
        }
        case "cellIs": return compares(rule, value, r, c);
        case "top10": return ranked(rule, value);
        case "aboveAverage": return aroundAverage(rule, value);
        case "duplicateValues": return repeats(rule, value);
        case "uniqueValues": return !isEmpty(value) && !isError(value) && !repeats(rule, value);
        case "containsBlanks": return !isError(value) && String(value ?? "").trim() === "";
        case "notContainsBlanks": return isError(value) || String(value ?? "").trim() !== "";
        case "containsErrors": return isError(value);
        case "notContainsErrors": return !isError(value);
        default: return false;
      }
    }

    function changeOf(rule, r, c) {
      const value = calc.valueAt(sheet, r, c);
      const drawn = { colorScale: scale, dataBar, iconSet: icon }[rule.type];
      if (drawn) return typeof value === "number" ? drawn(rule, value) : null;
      return applies(rule, value, r, c) ? rule.style || {} : null;
    }

    const ordered = rules.filter((rule) => rule.ranges.length).sort((a, b) => a.priority - b.priority);

    /** What the rules change on one cell, or null. The first rule wins where two disagree. */
    return function formatAt(r, c) {
      let result = null;
      for (const rule of ordered) {
        if (!rule.ranges.some((range) => covers(range, r, c))) continue;
        const change = changeOf(rule, r, c);
        if (!change) continue;
        result = { ...change, ...result };
        if (rule.stopIfTrue) break;
      }
      return result;
    };
  }

  return { create, ICONS };
});
