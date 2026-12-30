(() => {
  "use strict";

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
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
    return window.Ooxml.part(files, path);
  }

  function children(node, name) {
    return Array.from(node?.children || []).filter((item) => item.localName === name);
  }

  function child(node, name) {
    return children(node, name)[0];
  }

  function resolve(base, target) {
    return window.Ooxml.resolve(base, target);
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
    return window.LegacyStyles.tinted(`#${hex}`, tint);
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
      const width = kind.includes("medium") ? 2 : kind === "thick" || kind === "double" ? 3 : 1;
      const line = kind.includes("dash") ? "dashed" : kind.includes("dot") ? "dotted" : kind === "double" ? "double" : "solid";
      style[`border${side[0].toUpperCase()}${side.slice(1)}`] = `${width}px ${line} ${color(child(entry, "color"), theme) || "#000000"}`;
    }
    const diagonal = child(border, "diagonal");
    if (diagonal?.getAttribute("style")) {
      const shade = color(child(diagonal, "color"), theme) || "#000000";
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

  const DRAWN = ["colorScale", "dataBar", "iconSet"];

  function rangesOf(text) {
    return String(text || "").trim().split(/\s+/).flatMap((part) => {
      try {
        return part ? [XLSX.utils.decode_range(part.replace(/\$/g, ""))] : [];
      } catch {
        return []; // Not a range that the grid can address.
      }
    });
  }

  /** The points between which a color scale, a data bar, or an icon set divides the values. */
  function readLimits(detail) {
    return children(detail, "cfvo").map((node) => ({
      type: node.getAttribute("type"),
      value: child(node, "f")?.textContent ?? node.getAttribute("val"),
      above: node.getAttribute("gte") === "0",
    }));
  }

  /** One rule in the form that cell-rules.js applies, or null. */
  function readRule(item, ranges, styleOf, theme) {
    const type = item.getAttribute("type");
    const on = (name) => flagSet(item.getAttribute(name));
    const rule = {
      type,
      ranges,
      priority: Number(item.getAttribute("priority") || 9999),
      stopIfTrue: on("stopIfTrue"),
    };
    if (!DRAWN.includes(type)) {
      // A rule can also do nothing but keep the later ones away.
      rule.style = styleOf(item) || (rule.stopIfTrue ? {} : null);
      if (!rule.style) return null;
      return Object.assign(rule, {
        operator: item.getAttribute("operator"),
        text: item.getAttribute("text"),
        formulas: [...children(item, "formula"), ...children(item, "f")].map((formula) => formula.textContent),
        rank: Number(item.getAttribute("rank")) || 10,
        percent: on("percent"),
        bottom: on("bottom"),
        below: item.getAttribute("aboveAverage") === "0",
        orEqual: on("equalAverage"),
        deviations: Number(item.getAttribute("stdDev")) || 0,
      });
    }
    const detail = child(item, type);
    rule.limits = readLimits(detail);
    if (rule.limits.length < 2) return null;
    if (type === "colorScale") {
      rule.colors = children(detail, "color").map((node) => color(node, theme));
      return rule.colors.includes(null) ? null : rule;
    }
    const onlyShape = detail.getAttribute("showValue") === "0";
    if (type === "iconSet") {
      const own = children(detail, "cfIcon").map((node) =>
        ({ set: node.getAttribute("iconSet"), index: Number(node.getAttribute("iconId")) }));
      rule.icons = {
        set: detail.getAttribute("iconSet") || "3TrafficLights1",
        reverse: flagSet(detail.getAttribute("reverse")),
        onlyIcon: onlyShape,
        own: own.length ? own : null,
      };
      return rule;
    }
    const newer = item.namespaceURI !== MAIN;
    rule.bar = {
      color: color(child(detail, "color") || child(detail, "fillColor"), theme) || "#638ec6",
      negative: newer ? color(child(detail, "negativeFillColor"), theme) || "#ff0000" : null,
      axis: newer && detail.getAttribute("axisPosition") !== "none",
      toLeft: detail.getAttribute("direction") === "rightToLeft",
      shortest: Number(detail.getAttribute("minLength") ?? 10),
      longest: Number(detail.getAttribute("maxLength") ?? 90),
      onlyBar: onlyShape,
    };
    if (newer && flagSet(detail.getAttribute("negativeBarColorSameAsPositive"))) rule.bar.negative = null;
    return rule;
  }

  function readRules(xml, context) {
    const rules = [];
    const named = new Map();
    for (const group of xml?.getElementsByTagNameNS(MAIN, "conditionalFormatting") || []) {
      const ranges = rangesOf(group.getAttribute("sqref"));
      for (const item of children(group, "cfRule")) {
        const rule = readRule(item, ranges, (node) => context.differentials[Number(node.getAttribute("dxfId") ?? NaN)], context.theme);
        if (!rule) continue;
        rules.push(rule);
        const id = Array.from(item.getElementsByTagName("*")).find((node) => node.localName === "id");
        if (id) named.set(id.textContent.trim(), rule);
      }
    }
    // Excel 2010 and later keep more about a rule, and rules of new kinds, at the end of the sheet.
    const extra = xml ? child(xml.documentElement, "extLst") : null;
    for (const group of Array.from(extra?.getElementsByTagName("*") || []).filter((node) => node.localName === "conditionalFormatting")) {
      const ranges = rangesOf(child(group, "sqref")?.textContent);
      for (const item of children(group, "cfRule")) {
        const known = named.get(item.getAttribute("id"));
        const styleOf = (node) => (child(node, "dxf") ? differentialStyle(child(node, "dxf"), context.theme) : null);
        const rule = readRule(item, ranges, styleOf, context.theme);
        if (!rule) continue;
        if (!known) rules.push(rule);
        else if (known.type === "dataBar" && rule.type === "dataBar")
          Object.assign(known, { limits: rule.limits, bar: { ...rule.bar, color: known.bar.color } });
      }
    }
    return rules;
  }

  /** The fill of a conditional format, whose main color stands where a cell keeps its second one. */
  function differentialStyle(dxf, theme) {
    const pattern = child(child(dxf, "fill"), "patternFill");
    const kind = pattern?.getAttribute("patternType") || "solid";
    const fill = pattern && kind === "solid" ? color(child(pattern, "bgColor") || child(pattern, "fgColor"), theme) : null;
    return {
      ...fontStyle(child(dxf, "font"), theme),
      ...(fill ? { backgroundColor: fill, backgroundPattern: "none" } : kind === "solid" && pattern ? {} : fillStyle(child(dxf, "fill"), theme)),
      ...borderStyle(child(dxf, "border"), theme),
      ...alignmentStyle(child(dxf, "alignment")),
    };
  }

  /** The table styles that the workbook brings along, by name. */
  function ownTableStyles(root, theme) {
    const differences = children(child(root, "dxfs"), "dxf");
    return new Map(children(child(root, "tableStyles"), "tableStyle").map((node) => [node.getAttribute("name"),
      Object.fromEntries(children(node, "tableStyleElement").flatMap((element) => {
        const dxf = element.hasAttribute("dxfId") && differences[Number(element.getAttribute("dxfId"))];
        if (!dxf) return [];
        const between = (name) => {
          const line = child(child(dxf, "border"), name);
          if (!line?.getAttribute("style")) return "";
          // Read as if it were a line at the top.
          const holder = { children: [{ localName: "top", children: line.children, getAttribute: (key) => line.getAttribute(key) }] };
          return borderStyle(holder, theme).borderTop || "";
        };
        return [[element.getAttribute("type"), {
          style: differentialStyle(dxf, theme), across: between("horizontal"), down: between("vertical"), size: Number(element.getAttribute("size")) || 1,
        }]];
      }))]));
  }

  /** The tables of a sheet that have a look, for table-styles.js. */
  function styledTables(context, path, xml) {
    return tableDocuments(context.files, path, xml).flatMap((document) => {
      const table = document.documentElement;
      const info = child(table, "tableStyleInfo");
      const range = filterRange(table.getAttribute("ref"));
      const name = info?.getAttribute("name");
      const look = name && (context.tableStyles.get(name) || window.TableStyles.builtIn(name, context.theme));
      if (!look || !range) return [];
      const headers = table.getAttribute("headerRowCount");
      const marked = (key) => flagSet(info.getAttribute(key));
      return [{
        r1: range.s.r, c1: range.s.c, r2: range.e.r, c2: range.e.c, look,
        header: headers === "" || headers == null ? 1 : Number(headers) || 0, totals: Number(table.getAttribute("totalsRowCount")) || 0,
        firstColumn: marked("showFirstColumn"), lastColumn: marked("showLastColumn"),
        rowStripes: marked("showRowStripes"), columnStripes: marked("showColumnStripes"),
      }];
    });
  }

  /** The small charts inside cells, by address. */
  function readSparklines(xml, theme) {
    const found = new Map();
    for (const group of Array.from(xml.getElementsByTagName("*")).filter((node) => node.localName === "sparklineGroup")) {
      const flag = (name) => flagSet(group.getAttribute(name));
      const limit = (name) => (group.getAttribute(`${name}AxisType`) === "custom" ? Number(group.getAttribute(`manual${name === "min" ? "Min" : "Max"}`)) : null);
      const ink = (name) => color(child(group, `color${name}`), theme);
      const marks = Object.fromEntries(["first", "last", "high", "low", "negative"].filter(flag)
        .map((name) => [name, ink(name[0].toUpperCase() + name.slice(1)) || ink("Series")]));
      // Charts of one group may share their limits, so each knows what the others show.
      const shared = [];
      const days = flag("dateAxis") && child(group, "f")?.textContent.trim();
      const look = {
        ...(days ? { days } : {}),
        kind: { column: "column", stacked: "stacked" }[group.getAttribute("type")] || "line",
        color: ink("Series"), marks, markers: flag("markers") ? ink("Markers") || ink("Series") : null, axis: flag("displayXAxis") ? ink("Axis") || "#808080" : null,
        low: limit("min"), high: limit("max"), sameLow: group.getAttribute("minAxisType") === "group", sameHigh: group.getAttribute("maxAxisType") === "group", shared,
        width: Number(group.getAttribute("lineWeight")) || 0.75, empty: group.getAttribute("displayEmptyCellsAs") || "zero", backwards: flag("rightToLeft"),
      };
      for (const item of children(child(group, "sparklines"), "sparkline")) {
        const [place, source] = ["sqref", "f"].map((name) => child(item, name)?.textContent.trim());
        if (!place || !source) continue;
        shared.push(source);
        found.set(place.replace(/\$/g, ""), { ...look, source });
      }
    }
    return found;
  }

  function ColumnStyleIndex(ranges) {
    this.ranges = ranges;
  }

  ColumnStyleIndex.prototype.get = function (column) {
    let style;
    for (const range of this.ranges)
      if (column >= range.first && column <= range.last) style = range.style;
    return style;
  };

  function styleContext(workbook) {
    // XLS and ODS files, see legacy-styles.js.
    const legacy = (workbook?.SheetNames || []).map((name) => workbook.Sheets?.[name]?.["!styles"]);
    if (legacy.some((sheet) => sheet?.cells instanceof Map))
      return { legacy, defaultStyle: legacy.find(Boolean).base };
    const files = workbook?.files || {};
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
    const differentials = children(child(root, "dxfs"), "dxf").map((dxf) => differentialStyle(dxf, theme));
    // Only text with more than one font is needed, and most files have none.
    const sharedStrings = /<(?:\w+:)?r[\s>]/.test(window.Ooxml.textOf(files, "xl/sharedStrings.xml"))
      ? children(parse(files, "xl/sharedStrings.xml")?.documentElement, "si").map((item) => richRuns(item, theme)) : [];
    const book = parse(files, "xl/workbook.xml");
    const rels = parse(files, "xl/_rels/workbook.xml.rels");
    const paths = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      paths.set(relation.getAttribute("Id"), resolve("xl/workbook.xml", relation.getAttribute("Target")));
    }
    return {
      workbook,
      files,
      styles,
      differentials,
      tableStyles: ownTableStyles(root, theme),
      sharedStrings,
      paths,
      sheetNodes: book?.getElementsByTagNameNS(MAIN, "sheet") || [],
      theme,
      defaultStyle: styles[0] || {},
    };
  }

  function extractSheet(context, index) {
    if (context.legacy) {
      const { cells = new Map(), rows = new Map(), columns = [], runs = new Map(), rules = [] } = context.legacy[index] || {};
      return { cells, rows, columns: new ColumnStyleIndex(columns), runs, rules, tables: [], sparklines: new Map() };
    }
    const id = context.sheetNodes[index]?.getAttributeNS(REL, "id");
    const path = context.paths.get(id) || `xl/worksheets/sheet${index + 1}.xml`;
    const xml = parse(context.files, path);
    const cells = new Map();
    const rows = new Map();
    const columnRanges = [];
    const runs = new Map();
    for (const row of xml?.getElementsByTagNameNS(MAIN, "row") || []) {
      const rowIndex = Number(row.getAttribute("r")) - 1;
      const styleIndex = Number(row.getAttribute("s"));
      if (rowIndex >= 0 && row.getAttribute("customFormat") === "1" && context.styles[styleIndex])
        rows.set(rowIndex, context.styles[styleIndex]);
    }
    for (const col of xml?.getElementsByTagNameNS(MAIN, "col") || []) {
      const first = Number(col.getAttribute("min")) - 1;
      const last = Number(col.getAttribute("max")) - 1;
      const style = context.styles[Number(col.getAttribute("style"))];
      if (!style || !Number.isFinite(first) || !Number.isFinite(last) || last < 0 || first > last) continue;
      columnRanges.push({ first: Math.max(0, first), last, style });
    }
    if (xml) window.Ooxml.sheetCells(context.files, path, (address, styleIndex, type, value, node) => {
      if (!address) return;
      if (styleIndex > 0 && context.styles[styleIndex]) cells.set(address, context.styles[styleIndex]);
      if (type === "s") {
        if (context.sharedStrings[Number(value)]) runs.set(address, context.sharedStrings[Number(value)]);
      } else if (type === "inlineStr") {
        const inlineRuns = richRuns(child(node(), "is"), context.theme);
        if (inlineRuns) runs.set(address, inlineRuns);
      }
    });
    return { cells, rows, columns: new ColumnStyleIndex(columnRanges), runs, rules: readRules(xml, context), tables: xml ? styledTables(context, path, xml) : [], sparklines: xml ? readSparklines(xml, context.theme) : new Map() };
  }

  function extract(workbook) {
    const context = styleContext(workbook);
    if (!context) return null;
    const sheets = [];
    const rowStyles = [];
    const columnStyles = [];
    const richText = [];
    const conditionalRules = [];
    const tables = [];
    const sparklines = [];
    for (let index = 0; index < (workbook.SheetNames || []).length; index++) {
      const part = extractSheet(context, index);
      sheets.push(part.cells);
      rowStyles.push(part.rows);
      columnStyles.push(part.columns);
      richText.push(part.runs);
      conditionalRules.push(part.rules);
      tables.push(part.tables);
      sparklines.push(part.sparklines);
    }
    return {
      sheets,
      rowStyles,
      columnStyles,
      richText,
      conditionalRules,
      tables,
      sparklines,
      defaultStyle: context.defaultStyle,
    };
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

  // SheetJS keeps the filter range, but not the criteria that hide rows.
  function activeFilterSpans(xml, sheet) {
    if (!xml) return [];
    const spans = [];
    for (const filter of xml.getElementsByTagNameNS(MAIN, "autoFilter")) {
      const columns = children(filter, "filterColumn");
      if (!columns.some(SheetLogic.columnIsFiltering)) continue;
      const range = filterRange(filter.getAttribute("ref"));
      if (!range || range.e.r < range.s.r + 1) continue;
      const span = { r1: range.s.r + 1, r2: range.e.r };
      const summary = SheetLogic.describeFilter(sheet, filter, range);
      if (summary) {
        span.summary = summary;
        span.summaryKo = SheetLogic.describeFilter(sheet, filter, range, "ko");
      }
      spans.push(span);
    }
    return spans;
  }

  function relationshipPath(path) {
    const slash = path.lastIndexOf("/");
    return `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
  }

  function tableDocuments(files, sheetPath, xml) {
    const parts = xml.getElementsByTagNameNS(MAIN, "tablePart");
    if (!parts.length) return [];
    const rels = parse(files, relationshipPath(sheetPath));
    const targets = new Map();
    for (const relation of rels?.getElementsByTagNameNS(PKG_REL, "Relationship") || []) {
      if (relation.getAttribute("TargetMode") === "External") continue;
      targets.set(relation.getAttribute("Id"), relation.getAttribute("Target"));
    }
    return Array.from(parts, (part) => {
      const tablePath = resolve(sheetPath, targets.get(part.getAttributeNS(REL, "id")));
      return tablePath ? parse(files, tablePath) : null;
    }).filter(Boolean);
  }

  function tableFilterSpans(files, sheetPath, xml, sheet) {
    return tableDocuments(files, sheetPath, xml).flatMap((table) => activeFilterSpans(table, sheet));
  }

  // The tables that formulas can name, with 1-based cell positions.
  function tables(workbook) {
    try {
      const files = workbook?.files || {};
      const paths = worksheetPaths(workbook);
      return (workbook?.SheetNames || []).flatMap((sheet, index) => {
        const xml = paths[index] ? parse(files, paths[index]) : null;
        return (xml ? tableDocuments(files, paths[index], xml) : []).flatMap((document) => {
          const table = document.documentElement;
          const range = filterRange(table.getAttribute("ref"));
          const name = table.getAttribute("displayName") || table.getAttribute("name");
          if (!range || !name) return [];
          const headers = table.getAttribute("headerRowCount");
          return [{
            name,
            sheet,
            r1: range.s.r + 1,
            c1: range.s.c + 1,
            r2: range.e.r + 1,
            c2: range.e.c + 1,
            header: headers === "" || headers == null ? 1 : Number(headers) || 0,
            totals: Number(table.getAttribute("totalsRowCount")) || 0,
            columns: Array.from(table.getElementsByTagNameNS(MAIN, "tableColumn"), (column) =>
              column.getAttribute("name").replace(/_x([\dA-F]{4})_/gi, (_, code) => String.fromCharCode(parseInt(code, 16)))),
          }];
        });
      });
    } catch (error) {
      console.warn("Failed to read tables:", error);
      return [];
    }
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
      const storedPane = (index) => workbook.Sheets?.[workbook.SheetNames?.[index]]?.["!pane"] || null;
      const book = parse(files, "xl/workbook.xml");
      if (!book) return (workbook.SheetNames || []).map((_, index) => storedPane(index));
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
        if (!pane) return storedPane(index);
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
    const ref = SheetLogic.pivotRange(sheet.getAttribute("ref"));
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
            ref: SheetLogic.pivotRange(location?.getAttribute("ref")),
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

  function sheetStates(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const nodes = parse(workbook?.files || {}, "xl/workbook.xml")
        ?.getElementsByTagNameNS(MAIN, "sheet") || [];
      if (nodes.length) {
        return names.map((_, index) => {
          const state = nodes[index]?.getAttribute("state");
          if (state === "veryHidden") return "veryHidden";
          if (state === "hidden") return "hidden";
          return "visible";
        });
      }
    } catch (error) {
      console.warn("Failed to read sheet visibility:", error);
    }
    const meta = workbook?.Workbook?.Sheets || [];
    return names.map((_, index) => {
      if (meta[index]?.Hidden === 2) return "veryHidden";
      if (meta[index]?.Hidden === 1) return "hidden";
      return "visible";
    });
  }

  function cleanFormula(value) {
    return String(value ?? "").replace(/\s+/g, " ").trim();
  }

  function describeValidationKo(node) {
    const type = node.getAttribute("type") || "none";
    const first = cleanFormula(child(node, "formula1")?.textContent);
    const second = cleanFormula(child(node, "formula2")?.textContent);
    if (type === "list") {
      if (first.startsWith('"') && first.endsWith('"')) {
        const items = first.slice(1, -1).split(",").map((item) => item.trim()).filter(Boolean);
        const extra = items.length > 8 ? ` 외 ${items.length - 8}개` : "";
        return items.length ? `목록: ${items.slice(0, 8).join(", ")}${extra}` : "목록";
      }
      return first ? `목록 원본: ${first.replace(/\$/g, "")}` : "목록";
    }
    if (type === "custom") return `사용자 지정 규칙 ${first}`.trim();
    const name = {
      whole: "정수", decimal: "소수", date: "날짜", time: "시간", textLength: "글자 수",
    }[type];
    if (!name) return cleanLabel(node.getAttribute("prompt"), 120);
    const operator = node.getAttribute("operator") || "between";
    if (operator === "between") return second ? `${name} ${first} ~ ${second}` : `${name} ${first}`;
    if (operator === "notBetween") return `${name} ${first} ~ ${second} 제외`;
    const sign = {
      equal: "=", notEqual: "≠", greaterThan: ">", lessThan: "<",
      greaterThanOrEqual: "≥", lessThanOrEqual: "≤",
    }[operator];
    return sign ? `${name} ${sign} ${first}` : name;
  }

  function describeValidation(node) {
    const type = node.getAttribute("type") || "none";
    const formula1 = cleanFormula(child(node, "formula1")?.textContent);
    const formula2 = cleanFormula(child(node, "formula2")?.textContent);
    const prompt = cleanLabel(node.getAttribute("prompt"), 120);
    if (type === "list") {
      if (formula1.startsWith('"') && formula1.endsWith('"')) {
        const items = formula1.slice(1, -1).split(",").map((item) => item.trim()).filter(Boolean);
        const shown = items.slice(0, 8).join(", ");
        const extra = items.length > 8 ? `, +${items.length - 8} more` : "";
        return shown ? `List: ${shown}${extra}` : "List";
      }
      return formula1 ? `List from ${formula1.replace(/\$/g, "")}` : "List";
    }
    const labels = {
      whole: "Whole number",
      decimal: "Decimal",
      date: "Date",
      time: "Time",
      textLength: "Text length",
      custom: "Custom rule",
    };
    const name = labels[type];
    if (!name) return prompt;
    if (type === "custom") return formula1 ? `Custom rule ${formula1}` : name;
    const operator = node.getAttribute("operator") || "between";
    const phrases = {
      between: formula2 ? `${name} between ${formula1} and ${formula2}` : `${name} ${formula1}`,
      notBetween: `${name} not between ${formula1} and ${formula2}`,
      equal: `${name} equal to ${formula1}`,
      notEqual: `${name} not equal to ${formula1}`,
      greaterThan: `${name} greater than ${formula1}`,
      lessThan: `${name} less than ${formula1}`,
      greaterThanOrEqual: `${name} at least ${formula1}`,
      lessThanOrEqual: `${name} at most ${formula1}`,
    };
    return phrases[operator] || name;
  }

  function validations(workbook) {
    const names = workbook?.SheetNames || [];
    try {
      const files = workbook?.files || {};
      const paths = worksheetPaths(workbook);
      return names.map((_, index) => {
        const xml = paths[index] ? parse(files, paths[index]) : null;
        const rules = [];
        for (const node of xml?.getElementsByTagNameNS(MAIN, "dataValidation") || []) {
          const ranges = rangesOf(node.getAttribute("sqref"));
          const message = describeValidation(node);
          if (!ranges.length || !message) continue;
          rules.push({ ranges, message, messageKo: describeValidationKo(node) });
        }
        return rules;
      });
    } catch (error) {
      console.warn("Failed to read data validation:", error);
      return names.map(() => []);
    }
  }

  function validationMessage(rules, row, column, language = "en") {
    let message = "";
    for (const rule of rules || []) {
      if (rule.ranges.some((range) => row >= range.s.r && row <= range.e.r &&
          column >= range.s.c && column <= range.e.c))
        message = language === "ko" ? rule.messageKo : rule.message;
    }
    return message;
  }

  window.CellStyles = {
    extract,
    styleContext,
    extractSheet,
    freezePanes,
    outlines,
    filters,
    tables,
    threads,
    pivots,
    sheetStates,
    validations,
    validationMessage,
  };
})();
