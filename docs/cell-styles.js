(() => {
  "use strict";

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const decoder = new TextDecoder("utf-8");
  const themeOrder = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const indexedColors = [
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
    "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
    "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
    "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
    "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
    "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
  ];

  function parse(files, path) {
    const content = files[path]?.content;
    if (!content) return null;
    const source = typeof content === "string" ? content : decoder.decode(content);
    const document = new DOMParser().parseFromString(source, "application/xml");
    return document.getElementsByTagName("parsererror").length ? null : document;
  }

  function children(node, name) {
    return Array.from(node?.children || []).filter((item) => item.localName === name);
  }

  function child(node, name) {
    return children(node, name)[0];
  }

  function resolve(base, target) {
    if (!target || /^[a-z]+:/i.test(target)) return null;
    const parts = (target.startsWith("/")
      ? target.slice(1)
      : `${base.slice(0, base.lastIndexOf("/") + 1)}${target}`).split("/");
    const clean = [];
    for (const part of parts) {
      if (part === "..") clean.pop();
      else if (part && part !== ".") clean.push(part);
    }
    return clean.join("/");
  }

  function themeColors(files) {
    const document = parse(files, "xl/theme/theme1.xml");
    const scheme = document?.getElementsByTagNameNS(DRAWING, "clrScheme")[0];
    return themeOrder.map((name) => {
      const entry = child(scheme, name);
      const color = child(entry, "srgbClr")?.getAttribute("val") ||
        child(entry, "sysClr")?.getAttribute("lastClr");
      return /^[0-9a-f]{6}$/i.test(color || "") ? color : null;
    });
  }

  function color(node, theme) {
    if (!node || node.getAttribute("auto") === "1") return null;
    let hex = node.getAttribute("rgb");
    if (!hex) {
      const index = Number(node.getAttribute("theme"));
      if (node.hasAttribute("theme")) hex = theme[index];
      else if (node.hasAttribute("indexed")) hex = indexedColors[Number(node.getAttribute("indexed"))];
    }
    if (!/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(hex || "")) return null;
    hex = hex.slice(-6);
    const tint = Number(node.getAttribute("tint") || 0);
    if (tint) {
      hex = [0, 2, 4].map((i) => {
        const value = parseInt(hex.slice(i, i + 2), 16);
        const adjusted = Math.round(tint < 0 ? value * (1 + tint) : value + (255 - value) * tint);
        return Math.max(0, Math.min(255, adjusted)).toString(16).padStart(2, "0");
      }).join("");
    }
    return `#${hex}`;
  }

  function fontStyle(font, theme) {
    if (!font) return {};
    const style = {};
    const name = (child(font, "name") || child(font, "rFont"))?.getAttribute("val");
    const size = Number(child(font, "sz")?.getAttribute("val"));
    if (name) style.fontFamily = name;
    if (size >= 6 && size <= 72) style.fontSize = `${size}pt`;
    const enabled = (name) => {
      const entry = child(font, name);
      return entry && !["0", "false"].includes(entry.getAttribute("val"));
    };
    if (enabled("b")) style.fontWeight = "700";
    if (enabled("i")) style.fontStyle = "italic";
    const decoration = [];
    if (enabled("u")) decoration.push("underline");
    if (enabled("strike")) decoration.push("line-through");
    if (decoration.length) style.textDecoration = decoration.join(" ");
    const foreground = color(child(font, "color"), theme);
    if (foreground) style.color = foreground;
    const script = child(font, "vertAlign")?.getAttribute("val");
    if (["superscript", "subscript"].includes(script)) {
      style.verticalAlign = script === "superscript" ? "super" : "sub";
      style.fontSize = "0.8em";
    }
    return style;
  }

  function borderStyle(border, theme) {
    const style = {};
    for (const side of ["left", "right", "top", "bottom"]) {
      const entry = child(border, side);
      const kind = entry?.getAttribute("style");
      if (!kind) continue;
      const width = kind.includes("medium") ? 2 : kind.includes("thick") ? 3 : 1;
      const line = kind.includes("dash") ? "dashed" : kind.includes("dot") ? "dotted" : kind === "double" ? "double" : "solid";
      style[`border${side[0].toUpperCase()}${side.slice(1)}`] = `${width}px ${line} ${color(child(entry, "color"), theme) || "#687680"}`;
    }
    const diagonal = child(border, "diagonal");
    if (diagonal?.getAttribute("style")) {
      const shade = color(child(diagonal, "color"), theme) || "#687680";
      if (border.getAttribute("diagonalUp") === "1")
        style.diagonalUp = `linear-gradient(to top right, transparent calc(50% - 0.5px), ${shade} 50%, transparent calc(50% + 0.5px))`;
      if (border.getAttribute("diagonalDown") === "1")
        style.diagonalDown = `linear-gradient(to bottom right, transparent calc(50% - 0.5px), ${shade} 50%, transparent calc(50% + 0.5px))`;
    }
    return style;
  }

  function fillStyle(fill, theme) {
    const style = {};
    const pattern = child(fill, "patternFill");
    const kind = pattern?.getAttribute("patternType");
    const foreground = color(child(pattern, "fgColor"), theme);
    const background = color(child(pattern, "bgColor"), theme) || "#ffffff";
    if (kind === "solid" && foreground) {
      style.backgroundColor = foreground;
      style.backgroundPattern = "none";
    }
    else if (foreground && kind && kind !== "none" && kind !== "gray125") {
      style.backgroundColor = background;
      const patterns = {
        gray0625: `repeating-linear-gradient(45deg, ${foreground} 0 1px, transparent 1px 7px)`,
        gray125: `repeating-linear-gradient(45deg, ${foreground} 0 1px, transparent 1px 5px)`,
        lightDown: `repeating-linear-gradient(45deg, ${foreground} 0 1px, transparent 1px 7px)`,
        mediumGray: `repeating-linear-gradient(45deg, ${foreground} 0 2px, transparent 2px 5px)`,
        darkGray: `repeating-linear-gradient(45deg, ${foreground} 0 3px, transparent 3px 5px)`,
        lightGray: `repeating-linear-gradient(45deg, ${foreground} 0 1px, transparent 1px 4px)`,
        lightUp: `repeating-linear-gradient(-45deg, ${foreground} 0 1px, transparent 1px 7px)`,
        darkDown: `repeating-linear-gradient(45deg, ${foreground} 0 3px, transparent 3px 7px)`,
        darkUp: `repeating-linear-gradient(-45deg, ${foreground} 0 3px, transparent 3px 7px)`,
        lightHorizontal: `repeating-linear-gradient(0deg, ${foreground} 0 1px, transparent 1px 7px)`,
        darkHorizontal: `repeating-linear-gradient(0deg, ${foreground} 0 3px, transparent 3px 7px)`,
        lightVertical: `repeating-linear-gradient(90deg, ${foreground} 0 1px, transparent 1px 7px)`,
        darkVertical: `repeating-linear-gradient(90deg, ${foreground} 0 3px, transparent 3px 7px)`,
      };
      style.backgroundPattern = patterns[kind] ||
        `repeating-linear-gradient(45deg, ${foreground} 0 1px, transparent 1px 6px)`;
    }
    const gradient = child(fill, "gradientFill");
    if (gradient) {
      const stops = children(gradient, "stop").map((stop) => ({
        position: Number(stop.getAttribute("position")),
        value: color(child(stop, "color"), theme),
      })).filter((stop) => stop.value && stop.position >= 0 && stop.position <= 1);
      if (stops.length >= 2) {
        const points = stops.map((stop) => `${stop.value} ${Math.round(stop.position * 100)}%`).join(", ");
        const degree = Number(gradient.getAttribute("degree") || 0);
        style.backgroundPattern = gradient.getAttribute("type") === "path"
          ? `radial-gradient(${points})`
          : `linear-gradient(${(90 - degree + 360) % 360}deg, ${points})`;
      }
    }
    return style;
  }

  function alignmentStyle(alignment) {
    const style = {};
    const horizontal = alignment?.getAttribute("horizontal");
    const vertical = alignment?.getAttribute("vertical");
    if (["left", "center", "right", "justify"].includes(horizontal)) style.textAlign = horizontal;
    if (horizontal === "centerContinuous") style.textAlign = "center";
    if (vertical === "top") style.alignContent = "start";
    if (vertical === "center") style.alignContent = "center";
    if (vertical === "bottom") style.alignContent = "end";
    if (alignment?.getAttribute("wrapText") === "1") {
      style.whiteSpace = "pre-wrap";
      style.overflowWrap = "anywhere";
    }
    if (alignment?.getAttribute("shrinkToFit") === "1") style.shrinkToFit = true;
    const indent = Number(alignment?.getAttribute("indent") || 0);
    if (indent > 0 && indent <= 20) style[horizontal === "right" ? "paddingRight" : "paddingLeft"] = `${10 + indent * 12}px`;
    const rotation = Number(alignment?.getAttribute("textRotation") || 0);
    if (rotation >= 1 && rotation <= 180) style.rotation = rotation <= 90 ? -rotation : 180 - rotation;
    if (rotation === 255) style.writingMode = "vertical-rl";
    return style;
  }

  function richRuns(container, theme) {
    const runs = children(container, "r");
    if (!runs.length) return null;
    return runs.map((run) => ({
      text: child(run, "t")?.textContent || "",
      style: fontStyle(child(run, "rPr"), theme),
    }));
  }

  function interpolate(first, second, fraction) {
    const amount = Math.max(0, Math.min(1, fraction));
    const components = [1, 3, 5].map((start) => Math.round(
      parseInt(first.slice(start, start + 2), 16) * (1 - amount) +
      parseInt(second.slice(start, start + 2), 16) * amount,
    ));
    return `#${components.map((part) => part.toString(16).padStart(2, "0")).join("")}`;
  }

  function threshold(node, values) {
    const kind = node?.getAttribute("type");
    const raw = Number(node?.getAttribute("val"));
    if (kind === "min") return values[0];
    if (kind === "max") return values.at(-1);
    if (kind === "num") return raw;
    if (kind === "percent") return values[0] + (values.at(-1) - values[0]) * raw / 100;
    if (kind === "percentile") return values[Math.round((values.length - 1) * raw / 100)];
    return Number.isFinite(raw) ? raw : values[0];
  }

  function conditionalStyle(rule, cell) {
    const value = cell?.v;
    const text = value == null ? "" : String(value);
    const target = rule.text || "";
    if (rule.type === "colorScale") {
      if (!Number.isFinite(Number(value)) || value == null) return null;
      const points = rule.points;
      if (points?.length < 2) return null;
      const number = Number(value);
      let upper = points.findIndex((point) => number <= point.value);
      if (upper < 1) upper = upper < 0 ? points.length - 1 : 1;
      const left = points[upper - 1], right = points[upper];
      const fraction = right.value === left.value ? 0 :
        (number - left.value) / (right.value - left.value);
      return { backgroundColor: interpolate(left.color, right.color, fraction), backgroundPattern: "none" };
    }
    if (rule.type === "dataBar") {
      if (!Number.isFinite(Number(value)) || value == null || !rule.bounds) return null;
      const [min, max] = rule.bounds;
      const width = max === min ? 100 : Math.round(Math.max(0, Math.min(1, (Number(value) - min) / (max - min))) * 100);
      return { backgroundBar: `linear-gradient(90deg, ${rule.barColor}88 0%, ${rule.barColor}88 ${width}%, transparent ${width}%)` };
    }
    if (rule.type === "iconSet") {
      if (!Number.isFinite(Number(value)) || value == null || !rule.thresholds?.length) return null;
      let rank = 0;
      for (let i = 1; i < rule.thresholds.length; i++)
        if (Number(value) >= rule.thresholds[i]) rank = i;
      if (rule.reverse) rank = rule.thresholds.length - 1 - rank;
      const palette = rule.iconSet?.includes("Traffic") ? ["🔴", "🟡", "🟢"] :
        rule.iconSet?.includes("Symbols") ? ["✖", "!", "✔"] :
        rule.thresholds.length === 5 ? ["▼", "↘", "→", "↗", "▲"] :
        rule.thresholds.length === 4 ? ["▼", "↘", "↗", "▲"] : ["▼", "→", "▲"];
      const colors = palette.length === 3 ? ["#d34c46", "#dd9b23", "#248651"] :
        palette.length === 4 ? ["#d34c46", "#dd9b23", "#46a978", "#248651"] :
          ["#d34c46", "#dd9b23", "#4a94c9", "#46a978", "#248651"];
      return { icon: palette[Math.min(rank, palette.length - 1)], iconColor: colors[Math.min(rank, colors.length - 1)], hideValue: rule.hideValue };
    }
    const lowerText = text.toLocaleLowerCase();
    const lowerTarget = target.toLocaleLowerCase();
    if (rule.type === "containsText") return lowerText.includes(lowerTarget) ? rule.style : null;
    if (rule.type === "notContainsText") return !lowerText.includes(lowerTarget) ? rule.style : null;
    if (rule.type === "beginsWith") return lowerText.startsWith(lowerTarget) ? rule.style : null;
    if (rule.type === "endsWith") return lowerText.endsWith(lowerTarget) ? rule.style : null;
    if (rule.type !== "cellIs") return null;
    const number = Number(value);
    const first = Number(rule.formulas[0]);
    const second = Number(rule.formulas[1]);
    if (value == null) return null;
    if (!Number.isFinite(number) || !Number.isFinite(first)) {
      const comparison = String(rule.formulas[0] || "").replace(/^"|"$/g, "");
      if (rule.operator === "equal") return text === comparison ? rule.style : null;
      if (rule.operator === "notEqual") return text !== comparison ? rule.style : null;
      return null;
    }
    const compare = {
      equal: number === first,
      notEqual: number !== first,
      greaterThan: number > first,
      lessThan: number < first,
      greaterThanOrEqual: number >= first,
      lessThanOrEqual: number <= first,
      between: number >= first && number <= second,
      notBetween: number < first || number > second,
    };
    return compare[rule.operator] ? rule.style : null;
  }

  function conditionalFormats(rules, r, c, cell) {
    let result = null;
    for (const entry of rules || []) {
      if (r < entry.range.s.r || r > entry.range.e.r ||
          c < entry.range.s.c || c > entry.range.e.c) continue;
      const style = conditionalStyle(entry, cell);
      if (!style) continue;
      result = { ...style, ...result };
      if (entry.stopIfTrue) break;
    }
    return result;
  }

  function extract(workbook) {
    const files = workbook.files || {};
    const stylesXml = parse(files, "xl/styles.xml");
    if (!stylesXml) return null;
    const root = stylesXml.documentElement;
    const theme = themeColors(files);
    const fonts = children(child(root, "fonts"), "font");
    const fills = children(child(root, "fills"), "fill");
    const borders = children(child(root, "borders"), "border");
    const xfs = children(child(root, "cellXfs"), "xf");
    const styles = xfs.map((xf) => {
      const style = { ...fontStyle(fonts[Number(xf.getAttribute("fontId") || 0)], theme) };
      Object.assign(style, fillStyle(fills[Number(xf.getAttribute("fillId") || 0)], theme));
      Object.assign(style, borderStyle(borders[Number(xf.getAttribute("borderId") || 0)], theme));
      Object.assign(style, alignmentStyle(child(xf, "alignment")));
      return style;
    });
    const differentials = children(child(root, "dxfs"), "dxf").map((dxf) => ({
      ...fontStyle(child(dxf, "font"), theme),
      ...fillStyle(child(dxf, "fill"), theme),
      ...borderStyle(child(dxf, "border"), theme),
      ...alignmentStyle(child(dxf, "alignment")),
    }));
    const sharedStringsXml = parse(files, "xl/sharedStrings.xml");
    const sharedStrings = children(sharedStringsXml?.documentElement, "si")
      .map((item) => richRuns(item, theme));

    const book = parse(files, "xl/workbook.xml");
    const rels = parse(files, "xl/_rels/workbook.xml.rels");
    const paths = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      paths.set(relation.getAttribute("Id"), resolve("xl/workbook.xml", relation.getAttribute("Target")));
    }
    const sheetNodes = book?.getElementsByTagNameNS(MAIN, "sheet") || [];
    const sheets = [];
    const rowStyles = [];
    const columnStyles = [];
    const richText = [];
    const conditionalRules = [];
    workbook.SheetNames.forEach((_, index) => {
      const id = sheetNodes[index]?.getAttributeNS(REL, "id");
      const path = paths.get(id) || `xl/worksheets/sheet${index + 1}.xml`;
      const xml = parse(files, path);
      const cells = new Map();
      const rows = new Map();
      const columns = new Map();
      const runs = new Map();
      const rules = [];
      for (const row of xml?.getElementsByTagNameNS(MAIN, "row") || []) {
        const index = Number(row.getAttribute("r")) - 1;
        const styleIndex = Number(row.getAttribute("s"));
        if (index >= 0 && row.getAttribute("customFormat") === "1" && styles[styleIndex])
          rows.set(index, styles[styleIndex]);
      }
      for (const col of xml?.getElementsByTagNameNS(MAIN, "col") || []) {
        const first = Number(col.getAttribute("min")) - 1;
        const last = Number(col.getAttribute("max")) - 1;
        const style = styles[Number(col.getAttribute("style"))];
        if (!style) continue;
        for (let c = Math.max(0, first); c <= Math.min(199, last); c++) columns.set(c, style);
      }
      for (const node of xml?.getElementsByTagNameNS(MAIN, "c") || []) {
        const address = node.getAttribute("r");
        const styleIndex = Number(node.getAttribute("s") || 0);
        if (address && styleIndex > 0 && styles[styleIndex]) cells.set(address, styles[styleIndex]);
        if (!address) continue;
        if (node.getAttribute("t") === "s") {
          const index = Number(child(node, "v")?.textContent);
          if (sharedStrings[index]) runs.set(address, sharedStrings[index]);
        } else if (node.getAttribute("t") === "inlineStr") {
          const inlineRuns = richRuns(child(node, "is"), theme);
          if (inlineRuns) runs.set(address, inlineRuns);
        }
      }
      const formattingGroups = xml?.getElementsByTagNameNS(MAIN, "conditionalFormatting") || [];
      const needsRangeValues = Array.from(formattingGroups).some((group) =>
        children(group, "cfRule").some((rule) =>
          ["colorScale", "dataBar", "iconSet"].includes(rule.getAttribute("type"))));
      const numericCells = needsRangeValues ? Object.entries(workbook.Sheets[workbook.SheetNames[index]])
        .filter(([address, cell]) => address[0] !== "!" && cell?.t === "n" && Number.isFinite(Number(cell.v)))
        .map(([address, cell]) => ({ ...XLSX.utils.decode_cell(address), value: Number(cell.v) })) : [];
      for (const group of formattingGroups) {
        const ranges = (group.getAttribute("sqref") || "").split(/\s+/);
        for (const item of children(group, "cfRule")) {
          const type = item.getAttribute("type");
          const style = differentials[Number(item.getAttribute("dxfId"))];
          if (!style && !["colorScale", "dataBar", "iconSet"].includes(type)) continue;
          const rule = {
            type,
            operator: item.getAttribute("operator"),
            text: item.getAttribute("text"),
            formulas: children(item, "formula").map((formula) => formula.textContent),
            style,
            priority: Number(item.getAttribute("priority") || 9999),
            stopIfTrue: item.getAttribute("stopIfTrue") === "1",
          };
          for (const rangeText of ranges) {
            if (!rangeText) continue;
            try {
              const range = XLSX.utils.decode_range(rangeText);
              const entry = { ...rule, range };
              if (["colorScale", "dataBar", "iconSet"].includes(type)) {
                const values = numericCells.filter((cell) => cell.r >= range.s.r && cell.r <= range.e.r &&
                  cell.c >= range.s.c && cell.c <= range.e.c).map((cell) => cell.value).sort((a, b) => a - b);
                if (!values.length) continue;
                const detail = child(item, type);
                const limits = children(detail, "cfvo");
                if (type === "colorScale") {
                  const colors = children(detail, "color").map((item) => color(item, theme));
                  entry.points = limits.map((limit, i) => ({
                    value: threshold(limit, values), color: colors[i],
                  })).filter((point) => Number.isFinite(point.value) && point.color);
                } else if (type === "dataBar") {
                  entry.bounds = [threshold(limits[0], values), threshold(limits[1], values)];
                  entry.barColor = color(child(detail, "color"), theme) || "#638ec6";
                } else {
                  entry.thresholds = limits.map((limit) => threshold(limit, values));
                  entry.iconSet = detail?.getAttribute("iconSet") || "3Arrows";
                  entry.reverse = detail?.getAttribute("reverse") === "1";
                  entry.hideValue = detail?.getAttribute("showValue") === "0";
                }
              }
              rules.push(entry);
            }
            catch { /* Ignore malformed conditional-format ranges. */ }
          }
        }
      }
      rules.sort((a, b) => a.priority - b.priority);
      sheets.push(cells);
      rowStyles.push(rows);
      columnStyles.push(columns);
      richText.push(runs);
      conditionalRules.push(rules);
    });
    return { sheets, rowStyles, columnStyles, richText, conditionalRules, defaultStyle: styles[0] || {} };
  }

  function worksheetPaths(workbook) {
    const files = workbook?.files || {};
    const book = parse(files, "xl/workbook.xml");
    if (!book) return [];
    const rels = parse(files, "xl/_rels/workbook.xml.rels");
    const paths = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      paths.set(relation.getAttribute("Id"), resolve("xl/workbook.xml", relation.getAttribute("Target")));
    }
    const sheetNodes = book.getElementsByTagNameNS(MAIN, "sheet");
    return (workbook.SheetNames || []).map((_, index) => {
      const id = sheetNodes[index]?.getAttributeNS(REL, "id");
      return paths.get(id) || `xl/worksheets/sheet${index + 1}.xml`;
    });
  }

  function flagSet(value) {
    return value === "1" || value === "true";
  }

  // SheetJS keeps outline levels on rows and columns, but not which summary is
  // collapsed or whether the summary sits above the detail.
  function outlines(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const files = workbook?.files || {};
      const paths = worksheetPaths(workbook);
      return names.map((name, index) => {
        const stored = workbook.Sheets?.[name]?.["!outline"];
        let above = Boolean(stored?.above);
        let left = Boolean(stored?.left);
        const rowCollapsed = [];
        const colCollapsed = [];
        const xml = parse(files, paths[index]);
        if (xml) {
          const sheetPr = xml.getElementsByTagNameNS(MAIN, "sheetPr")[0];
          const outline = sheetPr ? child(sheetPr, "outlinePr") : null;
          if (outline && !stored) {
            const below = outline.getAttribute("summaryBelow");
            const right = outline.getAttribute("summaryRight");
            above = below === "0" || below === "false";
            left = right === "0" || right === "false";
          }
          for (const row of xml.getElementsByTagNameNS(MAIN, "row")) {
            if (!flagSet(row.getAttribute("collapsed"))) continue;
            const rowIndex = Number(row.getAttribute("r")) - 1;
            if (rowIndex >= 0) rowCollapsed.push(rowIndex);
          }
          for (const column of xml.getElementsByTagNameNS(MAIN, "col")) {
            if (!flagSet(column.getAttribute("collapsed"))) continue;
            const min = Number(column.getAttribute("min")) - 1;
            const max = Number(column.getAttribute("max")) - 1;
            if (!Number.isFinite(min) || min < 0) continue;
            const last = Math.min(
              Number.isFinite(max) && max >= min ? max : min,
              min + 16383,
            );
            for (let c = min; c <= last; c++) colCollapsed.push(c);
          }
        }
        return { above, left, rowCollapsed, colCollapsed };
      });
    } catch (error) {
      console.warn("Failed to read outlines:", error);
      return names.map(() => ({ above: false, left: false, rowCollapsed: [], colCollapsed: [] }));
    }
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

  function filterRange(ref) {
    if (!ref || typeof ref !== "string") return null;
    try {
      return XLSX.utils.decode_range(ref.replace(/\$/g, ""));
    } catch {
      return null;
    }
  }

  function dataRows(ref) {
    const range = filterRange(ref);
    if (!range) return null;
    const r1 = range.s.r + 1;
    const r2 = range.e.r;
    if (!Number.isFinite(r1) || !Number.isFinite(r2) || r2 < r1) return null;
    return { r1, r2 };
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

  function headerLabel(sheet, row, col) {
    const cell = sheet?.[XLSX.utils.encode_cell({ r: row, c: col })];
    return cleanFilterText(cell?.w ?? cell?.v ?? "") || `Column ${XLSX.utils.encode_col(col)}`;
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

  function valueList(filters) {
    const items = [];
    if (flagSet(filters.getAttribute("blank"))) items.push("blank");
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
      return joinOr([...items.slice(0, 3), `${extra} more`]);
    }
    return joinOr(items);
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

  function describeColumn(sheet, range, column) {
    const colId = Number(column.getAttribute("colId"));
    // colId counts from the first column of the filter, not from column A.
    const col = range.s.c + (Number.isFinite(colId) ? colId : 0);
    const header = headerLabel(sheet, range.s.r, col);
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

  function describeFilter(sheet, filter, range) {
    const parts = [];
    for (const column of children(filter, "filterColumn")) {
      if (!columnIsFiltering(column)) continue;
      const text = describeColumn(sheet, range, column);
      if (text) parts.push(text);
    }
    return parts.join(", and ");
  }

  // SheetJS keeps the filter range, but not the criteria that hide rows.
  function activeFilterSpans(xml, sheet) {
    if (!xml) return [];
    const spans = [];
    for (const filter of xml.getElementsByTagNameNS(MAIN, "autoFilter")) {
      const columns = children(filter, "filterColumn");
      if (!columns.some(columnIsFiltering)) continue;
      const range = filterRange(filter.getAttribute("ref"));
      if (!range || range.e.r < range.s.r + 1) continue;
      const span = { r1: range.s.r + 1, r2: range.e.r };
      const summary = describeFilter(sheet, filter, range);
      if (summary) span.summary = summary;
      spans.push(span);
    }
    return spans;
  }

  function relationshipPath(path) {
    const slash = path.lastIndexOf("/");
    return `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
  }

  function tableFilterSpans(files, sheetPath, xml, sheet) {
    const parts = xml.getElementsByTagNameNS(MAIN, "tablePart");
    if (!parts.length) return [];
    const rels = parse(files, relationshipPath(sheetPath));
    const targets = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      targets.set(relation.getAttribute("Id"), relation.getAttribute("Target"));
    }
    const spans = [];
    for (const part of parts) {
      const tablePath = resolve(sheetPath, targets.get(part.getAttributeNS(REL, "id")));
      spans.push(...activeFilterSpans(tablePath ? parse(files, tablePath) : null, sheet));
    }
    return spans;
  }

  function filters(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const files = workbook?.files || {};
      const paths = worksheetPaths(workbook);
      return names.map((name, index) => {
        const sheet = workbook.Sheets?.[name];
        const path = paths[index];
        const xml = path ? parse(files, path) : null;
        if (xml) return [...activeFilterSpans(xml, sheet), ...tableFilterSpans(files, path, xml, sheet)];
        const span = dataRows(sheet?.["!autofilter"]?.ref);
        return span ? [span] : [];
      });
    } catch (error) {
      console.warn("Failed to read filters:", error);
      return names.map(() => []);
    }
  }

  // SheetJS does not expose worksheet panes. Read frozen splits from the sheet XML.
  function freezePanes(workbook) {
    try {
      const files = workbook?.files || {};
      const book = parse(files, "xl/workbook.xml");
      if (!book) return [];
      const rels = parse(files, "xl/_rels/workbook.xml.rels");
      const paths = new Map();
      for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
        if (relation.getAttribute("TargetMode") === "External") continue;
        paths.set(relation.getAttribute("Id"), resolve("xl/workbook.xml", relation.getAttribute("Target")));
      }
      const sheetNodes = book.getElementsByTagNameNS(MAIN, "sheet");
      return (workbook.SheetNames || []).map((_, index) => {
        const id = sheetNodes[index]?.getAttributeNS(REL, "id");
        const path = paths.get(id) || `xl/worksheets/sheet${index + 1}.xml`;
        const xml = parse(files, path);
        const views = xml?.getElementsByTagNameNS(MAIN, "sheetView") || [];
        let pane = null;
        for (const view of views) {
          const candidate = child(view, "pane");
          if (!candidate) continue;
          pane = candidate;
          if (view.getAttribute("tabSelected") === "1") break;
        }
        if (!pane) return null;
        const mode = pane.getAttribute("state");
        if (mode !== "frozen" && mode !== "frozenSplit") return null;
        const cols = Math.max(0, Math.round(Number(pane.getAttribute("xSplit")) || 0));
        const rows = Math.max(0, Math.round(Number(pane.getAttribute("ySplit")) || 0));
        if (!rows && !cols) return null;
        let topRow = rows;
        let topCol = cols;
        const topLeft = pane.getAttribute("topLeftCell");
        if (topLeft) {
          try {
            const cell = XLSX.utils.decode_cell(topLeft);
            if (Number.isFinite(cell.r) && cell.r >= rows) topRow = cell.r;
            if (Number.isFinite(cell.c) && cell.c >= cols) topCol = cell.c;
          } catch {
            // Keep the split origin when topLeftCell is not a cell address.
          }
        }
        return { rows, cols, topRow, topCol };
      });
    } catch (error) {
      console.warn("Failed to read frozen panes:", error);
      return [];
    }
  }

  const THREAD_NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

  function namedElements(xml, name) {
    if (!xml) return [];
    const found = [...xml.getElementsByTagNameNS(THREAD_NS, name)];
    if (found.length) return found;
    return [...xml.getElementsByTagName("*")].filter((node) => node.localName === name);
  }

  function cleanCommentText(value) {
    const text = String(value ?? "").replace(/\r\n?/g, "\n").trim();
    return text.length > 2000 ? `${text.slice(0, 1999)}…` : text;
  }

  function commentWhen(value) {
    const match = /^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2})/.exec(String(value || ""));
    return match ? `${match[1]} ${match[2]}` : "";
  }

  // Matches the rows and columns the grid is willing to draw.
  function commentAddress(ref) {
    if (!ref || typeof ref !== "string") return "";
    try {
      const pos = XLSX.utils.decode_cell(ref.replace(/\$/g, "").split(":")[0]);
      if (pos.r < 0 || pos.c < 0 || pos.r >= 100000 || pos.c >= 1024) return "";
      return XLSX.utils.encode_cell(pos);
    } catch {
      return "";
    }
  }

  function personNames(files) {
    const rels = parse(files, "xl/_rels/workbook.xml.rels");
    let path = "xl/persons/person.xml";
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      const type = relation.getAttribute("Type") || "";
      if (!type.endsWith("/person")) continue;
      path = resolve("xl/workbook.xml", relation.getAttribute("Target")) || path;
      break;
    }
    const names = new Map();
    for (const person of namedElements(parse(files, path), "person")) {
      const id = person.getAttribute("id");
      const name = String(person.getAttribute("displayName") ?? "").replace(/\s+/g, " ").trim();
      if (!id || !name) continue;
      names.set(id, name.length > 80 ? `${name.slice(0, 79)}…` : name);
    }
    return names;
  }

  function readThreadedComments(xml) {
    return namedElements(xml, "threadedComment").map((node, index) => ({
      index,
      id: node.getAttribute("id") || "",
      parentId: node.getAttribute("parentId") || "",
      ref: commentAddress(node.getAttribute("ref")),
      personId: node.getAttribute("personId") || "",
      dT: node.getAttribute("dT") || "",
      done: flagSet(node.getAttribute("done")),
      text: cleanCommentText(child(node, "text")?.textContent || ""),
    }));
  }

  function threadRoot(item, byId) {
    let current = item;
    const seen = new Set();
    while (current?.parentId && byId.has(current.parentId) && !seen.has(current.id || current)) {
      seen.add(current.id || current);
      current = byId.get(current.parentId);
    }
    return current || item;
  }

  function orderThread(items, people) {
    const ids = new Set(items.map((item) => item.id).filter(Boolean));
    const children = new Map();
    for (const item of items) {
      const parent = item.parentId && ids.has(item.parentId) ? item.parentId : "";
      if (!children.has(parent)) children.set(parent, []);
      children.get(parent).push(item);
    }
    for (const list of children.values())
      list.sort((a, b) => (a.dT || "").localeCompare(b.dT || "") || a.index - b.index);
    const ordered = [];
    const seen = new Set();
    function visit(item, reply) {
      if (item.id && seen.has(item.id)) return;
      if (item.id) seen.add(item.id);
      if (item.text) {
        ordered.push({
          author: people.get(item.personId) || "",
          text: item.text,
          when: commentWhen(item.dT),
          reply,
          resolved: item.done,
        });
      }
      if (!item.id) return;
      for (const childComment of children.get(item.id) || []) visit(childComment, true);
    }
    for (const item of children.get("") || []) visit(item, false);
    const leftovers = items.filter((item) => !item.id || !seen.has(item.id));
    leftovers.sort((a, b) => (a.dT || "").localeCompare(b.dT || "") || a.index - b.index);
    for (const item of leftovers) visit(item, false);
    return ordered;
  }

  function groupThreads(items, people) {
    const byId = new Map(items.filter((item) => item.id).map((item) => [item.id, item]));
    const byCell = new Map();
    for (const item of items) {
      const ref = threadRoot(item, byId).ref || item.ref;
      if (!ref) continue;
      if (!byCell.has(ref)) byCell.set(ref, []);
      byCell.get(ref).push(item);
    }
    const grouped = new Map();
    for (const [ref, group] of byCell) {
      const ordered = orderThread(group, people);
      if (ordered.length) grouped.set(ref, ordered);
    }
    return grouped;
  }

  // SheetJS reads legacy notes onto cells, but not threaded comment replies.
  function threads(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const files = workbook?.files || {};
      const people = personNames(files);
      const paths = worksheetPaths(workbook);
      return names.map((_, index) => {
        const path = paths[index];
        const rels = path ? parse(files, relationshipPath(path)) : null;
        const items = [];
        for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
          if (relation.getAttribute("TargetMode") === "External") continue;
          const type = relation.getAttribute("Type") || "";
          if (!type.endsWith("/threadedComment")) continue;
          const target = resolve(path, relation.getAttribute("Target"));
          const xml = target ? parse(files, target) : null;
          for (const item of readThreadedComments(xml)) items.push({ ...item, index: items.length });
        }
        return groupThreads(items, people);
      });
    } catch (error) {
      console.warn("Failed to read threaded comments:", error);
      return names.map(() => new Map());
    }
  }

  function cleanLabel(value, limit) {
    const text = String(value ?? "").replace(/\s+/g, " ").trim();
    if (!text) return "";
    return text.length > limit ? `${text.slice(0, limit - 1)}…` : text;
  }

  function pivotRange(ref) {
    if (!ref || typeof ref !== "string") return "";
    const text = ref.replace(/\$/g, "").trim();
    if (!/^[A-Za-z]{1,3}[0-9]{1,7}(?::[A-Za-z]{1,3}[0-9]{1,7})?$/.test(text)) return "";
    return text.toUpperCase();
  }

  function firstNamed(xml, name) {
    if (!xml) return null;
    return xml.getElementsByTagNameNS(MAIN, name)[0]
      || [...xml.getElementsByTagName("*")].find((node) => node.localName === name)
      || null;
  }

  function readPivotSource(files, path) {
    const source = firstNamed(parse(files, path), "cacheSource");
    if (!source) return null;
    const type = source.getAttribute("type") || "";
    if (type === "external") return { kind: "external" };
    if (type === "consolidation") return { kind: "consolidation" };
    if (type === "scenario") return { kind: "scenario" };
    const sheet = child(source, "worksheetSource");
    if (!sheet) return null;
    if (sheet.getAttributeNS(REL, "id")) return { kind: "external" };
    const defined = cleanLabel(sheet.getAttribute("name"), 40);
    const ref = pivotRange(sheet.getAttribute("ref"));
    const sheetName = cleanLabel(sheet.getAttribute("sheet"), 31);
    if (sheetName || ref) return { kind: "sheet", sheet: sheetName, ref };
    if (defined) return { kind: "name", name: defined };
    return null;
  }

  function pivotCacheSources(files) {
    const book = parse(files, "xl/workbook.xml");
    const rels = parse(files, "xl/_rels/workbook.xml.rels");
    const paths = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      paths.set(relation.getAttribute("Id"), resolve("xl/workbook.xml", relation.getAttribute("Target")));
    }
    const sources = new Map();
    for (const cache of book?.getElementsByTagNameNS(MAIN, "pivotCache") || []) {
      const id = cache.getAttribute("cacheId");
      const path = paths.get(cache.getAttributeNS(REL, "id"));
      if (!id || !path) continue;
      const source = readPivotSource(files, path);
      if (source) sources.set(id, source);
    }
    return sources;
  }

  function sourceForPivot(files, pivotPath, cacheId, caches) {
    const rels = parse(files, relationshipPath(pivotPath));
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      const type = relation.getAttribute("Type") || "";
      if (!type.endsWith("/pivotCacheDefinition")) continue;
      const target = resolve(pivotPath, relation.getAttribute("Target"));
      const source = target ? readPivotSource(files, target) : null;
      if (source) return source;
    }
    return caches.get(String(cacheId || "")) || null;
  }

  // SheetJS keeps the cells a pivot last wrote, but not the pivot itself.
  function pivots(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const files = workbook?.files || {};
      const paths = worksheetPaths(workbook);
      const caches = pivotCacheSources(files);
      return names.map((_, index) => {
        const path = paths[index];
        const rels = path ? parse(files, relationshipPath(path)) : null;
        const found = [];
        for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
          if (relation.getAttribute("TargetMode") === "External") continue;
          const type = relation.getAttribute("Type") || "";
          if (!type.endsWith("/pivotTable")) continue;
          const target = resolve(path, relation.getAttribute("Target"));
          const definition = firstNamed(target ? parse(files, target) : null, "pivotTableDefinition");
          if (!definition) continue;
          const location = child(definition, "location");
          found.push({
            name: cleanLabel(definition.getAttribute("name"), 40),
            ref: pivotRange(location?.getAttribute("ref")),
            source: sourceForPivot(files, target, definition.getAttribute("cacheId"), caches),
          });
        }
        return found;
      });
    } catch (error) {
      console.warn("Failed to read pivot tables:", error);
      return names.map(() => []);
    }
  }

  window.CellStyles = { extract, conditionalFormats, freezePanes, outlines, filters, threads, pivots };
})();
