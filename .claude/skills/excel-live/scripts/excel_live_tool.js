/**
 * Excel Live Tool - winax COM Automation
 * Already open MS Excel instance control (real-time cell read/write)
 *
 * Usage:
 *   node excel_live_tool.js connect
 *   node excel_live_tool.js read [--sheet <name>]
 *   node excel_live_tool.js write-cell <addr> <value> [--sheet <name>]
 *   node excel_live_tool.js write-rows --json '<data>' [--start A1] [--delay 300] [--highlight] [--headers] [--sheet <name>]
 *   node excel_live_tool.js format <range> [--bg hex] [--bold] [--font-size n] [--font-color hex] [--align center] [--border]
 *   node excel_live_tool.js save <path>
 *
 * Exit codes:
 *   0 - Success
 *   1 - Error
 */

var winax = require("winax");
var fs = require("fs");
var pathModule = require("path");

// Excel color constants
var XL_NONE = -4142;
var HIGHLIGHT_COLOR = 0xE0FFFF;  // light cyan (BGR)

function sleep(ms) {
  var end = Date.now() + ms;
  while (Date.now() < end) { /* busy wait */ }
}

function rgbToBgr(hexStr) {
  hexStr = hexStr.replace(/^#/, "");
  if (hexStr.length !== 6) return 0;
  var r = parseInt(hexStr.substring(0, 2), 16);
  var g = parseInt(hexStr.substring(2, 4), 16);
  var b = parseInt(hexStr.substring(4, 6), 16);
  return b * 65536 + g * 256 + r;
}

function parseAddress(addr) {
  var match = addr.toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!match) {
    console.error("ERROR: Invalid cell address '" + addr + "'");
    process.exit(1);
  }
  var colStr = match[1];
  var row = parseInt(match[2], 10);
  var col = 0;
  for (var i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }
  return { row: row, col: col };
}

function getExcel() {
  try {
    return new winax.Object("Excel.Application", { activate: true });
  } catch (e) {
    try {
      var excel = new winax.Object("Excel.Application");
      excel.Visible = true;
      return excel;
    } catch (e2) {
      console.error("ERROR: Excel is not running. Please open Excel first.");
      process.exit(1);
    }
  }
}

function getSheet(excel, sheetName) {
  var wb;
  try { wb = excel.ActiveWorkbook; } catch (e) { wb = null; }
  if (!wb) wb = excel.Workbooks.Add();
  if (sheetName) {
    try { return wb.Sheets.Item(sheetName); } catch (e) {
      console.error("ERROR: Sheet '" + sheetName + "' not found.");
      process.exit(1);
    }
  }
  return excel.ActiveSheet;
}

// --- Commands ---

function cmdConnect(args) {
  var excel = getExcel();
  var wb;
  try { wb = excel.ActiveWorkbook; } catch (e) { wb = null; }
  if (!wb) wb = excel.Workbooks.Add();
  var wbName = wb ? wb.Name : "(none)";
  var shName;
  try { shName = excel.ActiveSheet.Name; } catch (e) { shName = "(none)"; }
  console.log("OK: Connected to Excel");
  console.log("  Workbook: " + wbName);
  console.log("  ActiveSheet: " + shName);
  if (wb) {
    var sheets = [];
    for (var i = 1; i <= wb.Sheets.Count; i++) sheets.push(wb.Sheets.Item(i).Name);
    console.log("  Sheets: " + sheets.join(", "));
  }
}

function cmdRead(args) {
  var excel = getExcel();
  var ws = getSheet(excel, args.sheet);
  var used = ws.UsedRange;
  if (!used) { console.log("[]"); return; }

  var rowsCount = used.Rows.Count;
  var colsCount = used.Columns.Count;
  var startRow = used.Row;
  var startCol = used.Column;

  // Read headers
  var headers = [];
  for (var c = 0; c < colsCount; c++) {
    var val = ws.Cells(startRow, startCol + c).Value;
    headers.push(val != null ? String(val) : "Col" + (c + 1));
  }

  // Read data
  var data = [];
  for (var r = 1; r < rowsCount; r++) {
    var rowData = {};
    for (var c = 0; c < colsCount; c++) {
      var val = ws.Cells(startRow + r, startCol + c).Value;
      if (val != null) {
        if (typeof val === "number" && val === Math.floor(val)) val = Math.floor(val);
        rowData[headers[c]] = val;
      } else {
        rowData[headers[c]] = "";
      }
    }
    data.push(rowData);
  }

  console.log(JSON.stringify(data, null, 2));
}

function cmdWriteCell(args) {
  var excel = getExcel();
  var ws = getSheet(excel, args.sheet);
  var pos = parseAddress(args.addr);
  if (args.formula) {
    ws.Cells(pos.row, pos.col).Formula = args.value;
    console.log("OK: " + args.addr + " = " + args.value + " (formula)");
  } else {
    ws.Cells(pos.row, pos.col).Value = args.value;
    console.log("OK: " + args.addr + " = " + args.value);
  }
}

function cmdWriteRows(args) {
  var excel = getExcel();
  var ws = getSheet(excel, args.sheet);

  var rows;
  try { rows = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON - " + e.message);
    process.exit(1);
  }

  if (!rows || rows.length === 0) {
    console.log("OK: No rows to write");
    return;
  }

  var pos = parseAddress(args.start);
  var startRow = pos.row;
  var startCol = pos.col;
  var delay = args.delay;
  var highlight = args.highlight;
  var headers = Object.keys(rows[0]);

  // Write header row
  if (args.headers) {
    for (var j = 0; j < headers.length; j++) {
      var cell = ws.Cells(startRow, startCol + j);
      cell.Value = headers[j];
      cell.Font.Bold = true;
      cell.Interior.Color = rgbToBgr("2563EB");
      cell.Font.Color = rgbToBgr("FFFFFF");
    }
    startRow++;
  }

  // Write data rows with animation
  for (var i = 0; i < rows.length; i++) {
    var currentRow = startRow + i;
    for (var j = 0; j < headers.length; j++) {
      var val = rows[i][headers[j]];
      ws.Cells(currentRow, startCol + j).Value = val != null ? val : "";
    }

    if (highlight) {
      var rng = ws.Range(ws.Cells(currentRow, startCol), ws.Cells(currentRow, startCol + headers.length - 1));
      rng.Interior.Color = HIGHLIGHT_COLOR;
    }

    console.log("[" + (i + 1) + "/" + rows.length + "] Row " + currentRow + " written");

    if (delay > 0 && i < rows.length - 1) sleep(delay);

    if (highlight && i > 0) {
      var prevRow = currentRow - 1;
      var prevRng = ws.Range(ws.Cells(prevRow, startCol), ws.Cells(prevRow, startCol + headers.length - 1));
      prevRng.Interior.ColorIndex = XL_NONE;
    }
  }

  // Clear last highlight
  if (highlight && rows.length > 0) {
    sleep(500);
    var lastRow = startRow + rows.length - 1;
    var lastRng = ws.Range(ws.Cells(lastRow, startCol), ws.Cells(lastRow, startCol + headers.length - 1));
    lastRng.Interior.ColorIndex = XL_NONE;
  }

  // Auto-fit
  var totalRows = rows.length + (args.headers ? 1 : 0);
  var fitStartRow = startRow - (args.headers ? 1 : 0);
  var fitRng = ws.Range(ws.Cells(fitStartRow, startCol), ws.Cells(fitStartRow + totalRows - 1, startCol + headers.length - 1));
  fitRng.Columns.AutoFit();

  console.log("OK: " + rows.length + " rows written starting at " + args.start);
}

function cmdFormat(args) {
  var excel = getExcel();
  var ws = getSheet(excel, args.sheet);
  var rng;
  try { rng = ws.Range(args.range); } catch (e) {
    console.error("ERROR: Invalid range '" + args.range + "'");
    process.exit(1);
  }

  if (args.bg) rng.Interior.Color = rgbToBgr(args.bg);
  if (args.bold) rng.Font.Bold = true;
  if (args.fontSize) rng.Font.Size = args.fontSize;
  if (args.fontColor) rng.Font.Color = rgbToBgr(args.fontColor);
  if (args.align) {
    var alignMap = { left: -4131, center: -4108, right: -4152 };
    if (alignMap[args.align]) rng.HorizontalAlignment = alignMap[args.align];
  }
  if (args.valign) {
    var valignMap = { top: -4160, center: -4108, bottom: -4107 };
    if (valignMap[args.valign]) rng.VerticalAlignment = valignMap[args.valign];
  }
  if (args.colWidth) rng.ColumnWidth = args.colWidth;
  if (args.rowHeight) rng.RowHeight = args.rowHeight;
  if (args.wrap) rng.WrapText = true;
  if (args.border) {
    for (var edge = 7; edge <= 12; edge++) {
      try {
        var border = rng.Borders.Item(edge);
        border.LineStyle = 1;
        border.Weight = 2;
        if (args.border !== true && args.border !== "true") {
          border.Color = rgbToBgr(args.border);
        }
      } catch (e) { /* ignore */ }
    }
  }
  if (args.numberFormat) rng.NumberFormat = args.numberFormat;
  if (args.autofit) rng.Columns.AutoFit();
  if (args.merge) rng.Merge();

  console.log("OK: Formatted " + args.range);
}

function cmdSave(args) {
  var excel = getExcel();
  var ws = getSheet(excel, args.sheet);
  var wb = excel.ActiveWorkbook;
  var fpath = pathModule.resolve(args.path);
  var fdir = pathModule.dirname(fpath);
  if (!fs.existsSync(fdir)) fs.mkdirSync(fdir, { recursive: true });
  excel.DisplayAlerts = false;
  wb.SaveAs(fpath, 51); // xlOpenXMLWorkbook
  excel.DisplayAlerts = true;
  console.log("OK: Saved - " + fpath);
}

// --- Arg parsing ---

function parseArgs(argv) {
  var args = {
    command: null, sheet: null, addr: null, value: null, formula: false, json: null,
    start: "A1", delay: 300, highlight: false, headers: false,
    range: null, bg: null, bold: false, fontSize: null, fontColor: null,
    align: null, valign: null, colWidth: null, rowHeight: null,
    wrap: false, border: null, autofit: false, numberFormat: null, merge: false, path: null,
  };
  var i = 2;
  if (argv[i] && !argv[i].startsWith("-")) {
    args.command = argv[i]; i++;
  }
  // Positional args for write-cell and format and save
  var positionals = [];
  while (i < argv.length) {
    if (argv[i].startsWith("--")) {
      switch (argv[i]) {
        case "--sheet": args.sheet = argv[++i]; break;
        case "--json": args.json = argv[++i]; break;
        case "--start": args.start = argv[++i]; break;
        case "--delay": args.delay = parseInt(argv[++i], 10); break;
        case "--highlight": args.highlight = true; break;
        case "--headers": args.headers = true; break;
        case "--bg": args.bg = argv[++i]; break;
        case "--bold": args.bold = true; break;
        case "--font-size": args.fontSize = parseInt(argv[++i], 10); break;
        case "--font-color": args.fontColor = argv[++i]; break;
        case "--align": args.align = argv[++i]; break;
        case "--valign": args.valign = argv[++i]; break;
        case "--col-width": args.colWidth = parseFloat(argv[++i]); break;
        case "--row-height": args.rowHeight = parseFloat(argv[++i]); break;
        case "--wrap": args.wrap = true; break;
        case "--border": {
          var next = argv[i + 1];
          if (next && !next.startsWith("--")) { args.border = argv[++i]; }
          else { args.border = true; }
          break;
        }
        case "--autofit": args.autofit = true; break;
        case "--number-format": args.numberFormat = argv[++i]; break;
        case "--merge": args.merge = true; break;
        case "--formula": args.formula = true; break;
        default: break;
      }
    } else {
      positionals.push(argv[i]);
    }
    i++;
  }

  // Assign positionals based on command
  if (args.command === "write-cell") {
    args.addr = positionals[0];
    args.value = positionals[1];
  } else if (args.command === "format") {
    args.range = positionals[0];
  } else if (args.command === "save") {
    args.path = positionals[0];
  }

  return args;
}

// --- Main ---

function main() {
  var args = parseArgs(process.argv);
  if (!args.command) {
    console.log("Usage: node excel_live_tool.js <command> [options]");
    console.log("Commands: connect, read, write-cell, write-rows, format, save");
    process.exit(1);
  }

  var cmds = {
    connect: cmdConnect,
    read: cmdRead,
    "write-cell": cmdWriteCell,
    "write-rows": cmdWriteRows,
    format: cmdFormat,
    save: cmdSave,
  };

  var fn = cmds[args.command];
  if (!fn) {
    console.error("ERROR: Unknown command '" + args.command + "'");
    process.exit(1);
  }
  fn(args);
}

main();
