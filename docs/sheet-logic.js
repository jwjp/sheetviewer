// Pure sheet helpers shared by the viewer and the Node tests.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.SheetLogic = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function columnName(index) {
    let name = "";
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
      name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
    }
    return name;
  }

  // SheetJS ignores lowercase letters while decoding, so this matches that result
  // for addresses the viewer already accepts.
  function decodeCell(address) {
    let row = 0;
    let col = 0;
    for (let i = 0; i < address.length; i++) {
      const code = address.charCodeAt(i);
      if (code >= 48 && code <= 57) row = 10 * row + (code - 48);
      else if (code >= 65 && code <= 90) col = 26 * col + (code - 64);
    }
    return { c: col - 1, r: row - 1 };
  }

  function parseAddress(ref) {
    const cleaned = ref.replace(/\$/g, "");
    if (!/^[A-Za-z]{1,3}[1-9][0-9]{0,6}(?::[A-Za-z]{1,3}[1-9][0-9]{0,6})?$/.test(cleaned))
      return null;
    if (cleaned.includes(":")) {
      const [start, end] = cleaned.split(":");
      return { s: decodeCell(start), e: decodeCell(end) };
    }
    const cell = decodeCell(cleaned);
    return { s: cell, e: cell };
  }

  function splitSheetAddress(text) {
    if (text.startsWith("'")) {
      let name = "";
      for (let i = 1; i < text.length; i++) {
        if (text[i] === "'") {
          if (text[i + 1] === "'") {
            name += "'";
            i++;
            continue;
          }
          if (text[i + 1] !== "!") return null;
          return { sheetName: name, ref: text.slice(i + 2) };
        }
        name += text[i];
      }
      return null;
    }
    const bang = text.indexOf("!");
    if (bang < 0) return { sheetName: null, ref: text };
    return { sheetName: text.slice(0, bang), ref: text.slice(bang + 1) };
  }

  function formulaSheetName(name) {
    const simple = /^[\p{L}_][\p{L}\p{N}._]*$/u.test(name) && !parseAddress(name);
    return simple ? name : `'${name.replaceAll("'", "''")}'`;
  }

  function tsvCell(value) {
    return /[\t\r\n"]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
  }

  function rowsToTsv(rows) {
    return rows.map((row) => row.map(tsvCell).join("\t")).join("\r\n");
  }

  function buildGroups(levels, summaryAfter) {
    const groups = [];
    for (let i = 0; i < levels.length; i++) {
      const level = levels[i] || 0;
      const neighbor = summaryAfter ? i - 1 : i + 1;
      if (neighbor < 0 || neighbor >= levels.length) continue;
      if ((levels[neighbor] || 0) <= level) continue;
      let start;
      let end;
      if (summaryAfter) {
        end = i - 1;
        start = end;
        while (start > 0 && (levels[start - 1] || 0) > level) start--;
      } else {
        start = i + 1;
        end = start;
        while (end + 1 < levels.length && (levels[end + 1] || 0) > level) end++;
      }
      groups.push({ summary: i, start, end, level: level + 1 });
    }
    return groups;
  }

  function groupStartsCollapsed(group, levels, fileHidden, collapsedSummaries) {
    if (collapsedSummaries) return collapsedSummaries.has(group.summary);
    const immediate = [];
    for (let index = group.start; index <= group.end; index++)
      if ((levels[index] || 0) === group.level) immediate.push(index);
    if (!immediate.length || !immediate.every((index) => fileHidden[index])) return false;
    if (fileHidden[group.summary] && (levels[group.summary] || 0) > 0) return false;
    return true;
  }

  function coveredByCollapsed(length, groups, collapsed) {
    const flags = Array(length).fill(false);
    groups.forEach((group, index) => {
      if (!collapsed[index]) return;
      const end = Math.min(group.end, length - 1);
      for (let cursor = group.start; cursor <= end; cursor++) flags[cursor] = true;
    });
    return flags;
  }

  function manualHiddenFlags(fileHidden, covered) {
    return fileHidden.map((hidden, index) => Boolean(hidden) && !covered[index]);
  }

  const FILTER_CRITERIA = ["top10", "dynamicFilter", "colorFilter", "iconFilter"];
  const DYNAMIC_FILTERS = {
    aboveAverage: "above average",
    belowAverage: "below average",
    tomorrow: "tomorrow",
    today: "today",
    yesterday: "yesterday",
    nextWeek: "next week",
    thisWeek: "this week",
    lastWeek: "last week",
    nextMonth: "next month",
    thisMonth: "this month",
    lastMonth: "last month",
    nextQuarter: "next quarter",
    thisQuarter: "this quarter",
    lastQuarter: "last quarter",
    nextYear: "next year",
    thisYear: "this year",
    lastYear: "last year",
    yearToDate: "year to date",
    Q1: "Q1",
    Q2: "Q2",
    Q3: "Q3",
    Q4: "Q4",
    M1: "January",
    M2: "February",
    M3: "March",
    M4: "April",
    M5: "May",
    M6: "June",
    M7: "July",
    M8: "August",
    M9: "September",
    M10: "October",
    M11: "November",
    M12: "December",
  };
  const DYNAMIC_FILTERS_KO = {
    aboveAverage: "평균 초과",
    belowAverage: "평균 미만",
    tomorrow: "내일",
    today: "오늘",
    yesterday: "어제",
    nextWeek: "다음 주",
    thisWeek: "이번 주",
    lastWeek: "지난주",
    nextMonth: "다음 달",
    thisMonth: "이번 달",
    lastMonth: "지난달",
    nextQuarter: "다음 분기",
    thisQuarter: "이번 분기",
    lastQuarter: "지난 분기",
    nextYear: "내년",
    thisYear: "올해",
    lastYear: "작년",
    yearToDate: "올해 현재까지",
    Q1: "1분기",
    Q2: "2분기",
    Q3: "3분기",
    Q4: "4분기",
    ...Object.fromEntries(Array.from({ length: 12 }, (_, index) => [`M${index + 1}`, `${index + 1}월`])),
  };

  function children(node, name) {
    return Array.from(node?.children || []).filter((item) => item.localName === name);
  }

  function child(node, name) {
    return children(node, name)[0];
  }

  function flagSet(value) {
    return value === "1" || value === "true";
  }

  function columnIsFiltering(column) {
    if (FILTER_CRITERIA.some((name) => child(column, name))) return true;
    const filters = child(column, "filters");
    if (filters && (flagSet(filters.getAttribute("blank")) ||
        children(filters, "filter").length || children(filters, "dateGroupItem").length))
      return true;
    const custom = child(column, "customFilters");
    return Boolean(custom && children(custom, "customFilter").length);
  }

  function cleanFilterText(value) {
    const text = String(value ?? "").replace(/\s+/g, " ").trim();
    if (!text) return "";
    return text.length > 40 ? `${text.slice(0, 39)}…` : text;
  }

  function joinOr(items) {
    if (items.length <= 1) return items[0] || "";
    if (items.length === 2) return `${items[0]} or ${items[1]}`;
    return `${items.slice(0, -1).join(", ")}, or ${items.at(-1)}`;
  }

  function headerLabel(sheet, row, col, korean) {
    const cell = sheet?.[`${columnName(col)}${row + 1}`];
    return cleanFilterText(cell?.w ?? cell?.v ?? "") ||
      (korean ? `${columnName(col)}열` : `Column ${columnName(col)}`);
  }

  function dateGroupText(item) {
    const year = item.getAttribute("year");
    const month = item.getAttribute("month");
    const day = item.getAttribute("day");
    const parts = [];
    if (year) parts.push(year);
    if (month) parts.push(String(month).padStart(2, "0"));
    if (day) parts.push(String(day).padStart(2, "0"));
    let text = parts.join("-");
    const hour = item.getAttribute("hour");
    const minute = item.getAttribute("minute");
    if (hour) {
      const time = [hour, minute].filter(Boolean).map((part) => String(part).padStart(2, "0")).join(":");
      text = text ? `${text} ${time}` : time;
    }
    return text;
  }

  function valueList(filters, korean) {
    const items = [];
    if (flagSet(filters.getAttribute("blank"))) items.push(korean ? "빈 칸" : "blank");
    for (const item of children(filters, "filter")) {
      const text = cleanFilterText(item.getAttribute("val"));
      if (text) items.push(text);
    }
    for (const item of children(filters, "dateGroupItem")) {
      const text = dateGroupText(item);
      if (text) items.push(text);
    }
    if (items.length > 4) {
      const extra = items.length - 3;
      if (korean) return `${items.slice(0, 3).join(", ")} 외 ${extra}개`;
      return joinOr([...items.slice(0, 3), `${extra} more`]);
    }
    return korean ? items.join(", ") : joinOr(items);
  }

  function customClauseKo(filter) {
    const words = {
      notEqual: "아님",
      greaterThan: "초과",
      greaterThanOrEqual: "이상",
      lessThan: "미만",
      lessThanOrEqual: "이하",
    };
    return `${cleanFilterText(filter.getAttribute("val"))} ${words[filter.getAttribute("operator")] || ""}`.trim();
  }

  function customClause(filter) {
    const words = {
      equal: "is",
      notEqual: "is not",
      greaterThan: "is greater than",
      greaterThanOrEqual: "is at least",
      lessThan: "is less than",
      lessThanOrEqual: "is at most",
    };
    const phrase = words[filter.getAttribute("operator") || "equal"] || "is";
    return `${phrase} ${cleanFilterText(filter.getAttribute("val"))}`.trim();
  }

  function describeColumnKo(column, header) {
    const filters = child(column, "filters");
    if (filters) {
      const list = valueList(filters, true);
      return list ? `${header}: ${list}` : "";
    }
    const custom = child(column, "customFilters");
    if (custom) {
      const clauses = children(custom, "customFilter").map(customClauseKo).filter(Boolean);
      return clauses.length
        ? `${header}: ${clauses.join(flagSet(custom.getAttribute("and")) ? " 그리고 " : " 또는 ")}`
        : "";
    }
    const top = child(column, "top10");
    if (top) {
      const which = top.getAttribute("top") == null || flagSet(top.getAttribute("top")) ? "상위" : "하위";
      return `${header}: ${which} ${top.getAttribute("val") || ""}${flagSet(top.getAttribute("percent")) ? "%" : "개"}`;
    }
    const dynamic = child(column, "dynamicFilter");
    if (dynamic) return `${header}: ${DYNAMIC_FILTERS_KO[dynamic.getAttribute("type")] || "동적 필터"}`;
    const color = child(column, "colorFilter");
    if (color) {
      const font = color.getAttribute("cellColor") === "0" || color.getAttribute("cellColor") === "false";
      return `${header}: ${font ? "글꼴 색" : "채우기 색"} 필터`;
    }
    return child(column, "iconFilter") ? `${header}: 아이콘 필터` : "";
  }

  function describeColumn(sheet, range, column, korean) {
    const colId = Number(column.getAttribute("colId"));
    // colId counts from the first column of the filter, not from column A.
    const col = range.s.c + (Number.isFinite(colId) ? colId : 0);
    const header = headerLabel(sheet, range.s.r, col, korean);
    if (korean) return describeColumnKo(column, header);
    const filters = child(column, "filters");
    if (filters) {
      const list = valueList(filters);
      return list ? `${header} is ${list}` : "";
    }
    const custom = child(column, "customFilters");
    if (custom) {
      const clauses = children(custom, "customFilter").map(customClause).filter(Boolean);
      if (!clauses.length) return "";
      const joiner = flagSet(custom.getAttribute("and")) ? " and " : " or ";
      return `${header} ${clauses.join(joiner)}`;
    }
    const top = child(column, "top10");
    if (top) {
      const which = top.getAttribute("top") == null || flagSet(top.getAttribute("top")) ? "top" : "bottom";
      const percent = flagSet(top.getAttribute("percent")) ? "%" : "";
      return `${header} is the ${which} ${top.getAttribute("val") || ""}${percent}`.trim();
    }
    const dynamic = child(column, "dynamicFilter");
    if (dynamic) {
      const label = DYNAMIC_FILTERS[dynamic.getAttribute("type")];
      return label ? `${header} is ${label}` : `${header} has a dynamic filter`;
    }
    const color = child(column, "colorFilter");
    if (color) {
      const font = color.getAttribute("cellColor") === "0" || color.getAttribute("cellColor") === "false";
      return `${header} has a ${font ? "font-color" : "fill"} filter`;
    }
    if (child(column, "iconFilter")) return `${header} has an icon filter`;
    return "";
  }

  function describeFilter(sheet, filter, range, language = "en") {
    const korean = language === "ko";
    const parts = [];
    for (const column of children(filter, "filterColumn")) {
      if (!columnIsFiltering(column)) continue;
      const text = describeColumn(sheet, range, column, korean);
      if (text) parts.push(text);
    }
    return parts.join(korean ? ", " : ", and ");
  }

  function viewHiddenRows(rowCount, colCount, query, textAt) {
    const needle = String(query ?? "").trim().toLocaleLowerCase();
    if (!needle) return [];
    const hidden = [];
    for (let r = 0; r < rowCount; r += 1) {
      let matched = false;
      for (let c = 0; c < colCount; c += 1) {
        const value = textAt(r, c);
        if (!value) continue;
        if (String(value).toLocaleLowerCase().includes(needle)) {
          matched = true;
          break;
        }
      }
      hidden[r] = !matched;
    }
    return hidden;
  }

  function pivotRange(ref) {
    if (!ref || typeof ref !== "string") return "";
    const text = ref.replace(/\$/g, "").trim();
    if (!/^[A-Za-z]{1,3}[0-9]{1,7}(?::[A-Za-z]{1,3}[0-9]{1,7})?$/.test(text)) return "";
    return text.toUpperCase();
  }

  return {
    columnName,
    parseAddress,
    splitSheetAddress,
    formulaSheetName,
    tsvCell,
    rowsToTsv,
    buildGroups,
    groupStartsCollapsed,
    coveredByCollapsed,
    manualHiddenFlags,
    columnIsFiltering,
    describeFilter,
    viewHiddenRows,
    pivotRange,
  };
});
