/**
 * Word Live Tool v3 - docx library + COM reload
 * Renders with report_tool.js code EXACTLY, COM only for Word reload
 *
 * Each command: update state.json -> regenerate .docx -> reload in Word
 *
 * Commands:
 *   node word_live_tool.js init --json '{"title":"..","subtitle":"..","date":"..","author":".."}'
 *   node word_live_tool.js add-heading "text" [--num 1]
 *   node word_live_tool.js add-text "text"
 *   node word_live_tool.js add-kpi --json '[{"label":"..","value":"..","sub":".."}]'
 *   node word_live_tool.js add-callout "text" [--label "KEY INSIGHT"]
 *   node word_live_tool.js add-table --json '{"headers":[..],"rows":[[..]]}'
 *   node word_live_tool.js add-bullets --json '["item1","item2"]'
 *   node word_live_tool.js add-image "path.png" [--width 550] [--height 340] [--caption "text"]
 *   node word_live_tool.js add-separator
 *   node word_live_tool.js set-header-footer --json '{"header":"..","footer":".."}'
 *   node word_live_tool.js save "output.docx"
 *   node word_live_tool.js save-pdf "output.pdf"
 */

var docx = require("docx");
var winax = require("winax");
var fs = require("fs");
var pathModule = require("path");

var DATA_DIR = pathModule.join(__dirname, "..", "data");
var STATE_PATH = pathModule.join(DATA_DIR, "state.json");
var PREVIEW_PATH = pathModule.join(DATA_DIR, "live_preview.docx");

// --- Color palette (EXACT copy from report_tool.js) ---
var COLORS = {
  primary: "2563EB",
  primaryDark: "1D4ED8",
  primaryLight: "DBEAFE",
  primaryBg: "EFF6FF",
  dark: "111827",
  text: "374151",
  textLight: "6B7280",
  muted: "9CA3AF",
  border: "E5E7EB",
  borderLight: "F3F4F6",
  white: "FFFFFF",
  success: "059669",
  successBg: "ECFDF5",
  warning: "D97706",
  warningBg: "FFFBEB"
};

// --- State management ---

function loadState() {
  if (!fs.existsSync(STATE_PATH)) {
    return { title: "", subtitle: "", date: "", author: "", headerText: "", footerText: "", elements: [] };
  }
  return JSON.parse(fs.readFileSync(STATE_PATH, "utf-8"));
}

function saveState(state) {
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(STATE_PATH, JSON.stringify(state, null, 2), "utf-8");
}

// --- Rich text parser (from report_tool.js) ---

function parseRichText(text, baseSize, baseColor) {
  var runs = [];
  var parts = text.split(/(\*\*[^*]+\*\*)/g);
  for (var i = 0; i < parts.length; i++) {
    var part = parts[i];
    if (!part) continue;
    if (part.startsWith("**") && part.endsWith("**")) {
      runs.push(new docx.TextRun({
        text: part.slice(2, -2),
        bold: true, size: baseSize, color: COLORS.dark, font: "맑은 고딕"
      }));
    } else {
      runs.push(new docx.TextRun({
        text: part,
        size: baseSize, color: baseColor || COLORS.text, font: "맑은 고딕"
      }));
    }
  }
  return runs;
}

// --- KPI Card builder (from report_tool.js) ---

function buildKpiCards(kpis) {
  var cells = [];
  for (var k = 0; k < kpis.length; k++) {
    var kpi = kpis[k];
    var cellChildren = [];
    cellChildren.push(new docx.Paragraph({
      children: [new docx.TextRun({ text: kpi.label, size: 18, color: COLORS.textLight, font: "맑은 고딕" })],
      spacing: { after: 40 }
    }));
    cellChildren.push(new docx.Paragraph({
      children: [new docx.TextRun({ text: kpi.value, bold: true, size: 32, color: COLORS.primary, font: "맑은 고딕" })],
      spacing: { after: 30 }
    }));
    if (kpi.sub) {
      cellChildren.push(new docx.Paragraph({
        children: [new docx.TextRun({ text: kpi.sub, size: 16, color: COLORS.muted, font: "맑은 고딕" })]
      }));
    }
    cells.push(new docx.TableCell({
      children: cellChildren,
      shading: { fill: COLORS.primaryBg },
      borders: {
        top: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryLight },
        bottom: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryLight },
        left: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryLight },
        right: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryLight }
      },
      margins: { top: 160, bottom: 160, left: 200, right: 200 },
      verticalAlign: docx.VerticalAlign.CENTER
    }));
  }
  return new docx.Table({
    rows: [new docx.TableRow({ children: cells })],
    width: { size: 100, type: docx.WidthType.PERCENTAGE }
  });
}

// --- Build document children from state (report_tool.js rendering) ---

function buildChildren(state) {
  var children = [];

  // === COVER (same as report_tool.js) ===
  children.push(new docx.Paragraph({
    border: { bottom: { style: docx.BorderStyle.SINGLE, size: 18, color: COLORS.primary } },
    spacing: { after: 500 }
  }));

  children.push(new docx.Paragraph({
    children: [new docx.TextRun({ text: state.title || "Report", bold: true, size: 56, color: COLORS.dark, font: "맑은 고딕" })],
    spacing: { after: 140 }
  }));

  if (state.subtitle) {
    children.push(new docx.Paragraph({
      children: [new docx.TextRun({ text: state.subtitle, size: 28, color: COLORS.textLight, font: "맑은 고딕" })],
      spacing: { after: 200 }
    }));
  }

  var metaParts = [];
  if (state.date) metaParts.push(state.date);
  if (state.author) metaParts.push(state.author);
  if (metaParts.length > 0) {
    children.push(new docx.Paragraph({
      children: [new docx.TextRun({ text: metaParts.join("   |   "), size: 20, color: COLORS.muted, font: "맑은 고딕" })],
      spacing: { after: 200 }
    }));
  }

  children.push(new docx.Paragraph({
    border: { bottom: { style: docx.BorderStyle.SINGLE, size: 4, color: COLORS.border } },
    spacing: { after: 400 }
  }));

  // === ELEMENTS ===
  var elements = state.elements || [];
  for (var i = 0; i < elements.length; i++) {
    var el = elements[i];

    switch (el.type) {
      case "heading":
        var numStr = el.num ? (el.num < 10 ? "0" + el.num : String(el.num)) + "  " : "";
        children.push(new docx.Paragraph({
          children: [
            new docx.TextRun({ text: numStr, bold: true, size: 28, color: COLORS.primary, font: "맑은 고딕" }),
            new docx.TextRun({ text: el.text, bold: true, size: 28, color: COLORS.dark, font: "맑은 고딕" })
          ],
          spacing: { before: 400, after: 60 }
        }));
        children.push(new docx.Paragraph({
          border: { bottom: { style: docx.BorderStyle.SINGLE, size: 2, color: COLORS.primary } },
          spacing: { after: 200 }
        }));
        break;

      case "text":
        var lines = el.text.split("\n");
        for (var l = 0; l < lines.length; l++) {
          if (lines[l].trim() === "") {
            children.push(new docx.Paragraph({ spacing: { after: 80 } }));
          } else {
            children.push(new docx.Paragraph({
              children: parseRichText(lines[l], 21, COLORS.text),
              spacing: { after: 80, line: 300 },
              indent: { left: 80 }
            }));
          }
        }
        break;

      case "kpi":
        children.push(new docx.Paragraph({ spacing: { after: 120 } }));
        children.push(buildKpiCards(el.kpis));
        children.push(new docx.Paragraph({ spacing: { after: 200 } }));
        break;

      case "bullets":
        children.push(new docx.Paragraph({ spacing: { after: 60 } }));
        for (var b = 0; b < el.items.length; b++) {
          children.push(new docx.Paragraph({
            children: parseRichText(el.items[b], 21, COLORS.text),
            bullet: { level: 0 },
            spacing: { after: 60, line: 280 },
            indent: { left: 400 }
          }));
        }
        children.push(new docx.Paragraph({ spacing: { after: 120 } }));
        break;

      case "callout":
        children.push(new docx.Paragraph({
          children: [new docx.TextRun({ text: el.label || "KEY INSIGHT", bold: true, size: 16, color: COLORS.primaryDark, font: "맑은 고딕" })],
          spacing: { before: 120 },
          indent: { left: 500, right: 400 },
          shading: { fill: COLORS.primaryBg },
          border: { left: { style: docx.BorderStyle.SINGLE, size: 16, color: COLORS.primary } }
        }));
        children.push(new docx.Paragraph({
          children: parseRichText(el.text, 21, COLORS.primaryDark),
          spacing: { after: 120 },
          indent: { left: 500, right: 400 },
          shading: { fill: COLORS.primaryBg },
          border: { left: { style: docx.BorderStyle.SINGLE, size: 16, color: COLORS.primary } }
        }));
        children.push(new docx.Paragraph({ spacing: { after: 100 } }));
        break;

      case "table":
        var tableRows = [];
        tableRows.push(new docx.TableRow({
          tableHeader: true,
          children: el.headers.map(function (h) {
            return new docx.TableCell({
              children: [new docx.Paragraph({
                children: [new docx.TextRun({ text: String(h), bold: true, size: 19, color: COLORS.white, font: "맑은 고딕" })],
                alignment: docx.AlignmentType.CENTER
              })],
              shading: { fill: COLORS.primary },
              verticalAlign: docx.VerticalAlign.CENTER,
              margins: { top: 80, bottom: 80, left: 100, right: 100 },
              borders: {
                top: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryDark },
                bottom: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryDark },
                left: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryDark },
                right: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.primaryDark }
              }
            });
          })
        }));
        for (var r = 0; r < el.rows.length; r++) {
          var row = el.rows[r];
          var isEven = r % 2 === 0;
          tableRows.push(new docx.TableRow({
            children: row.map(function (cell, cellIdx) {
              var align = cellIdx === 0 ? docx.AlignmentType.LEFT : docx.AlignmentType.RIGHT;
              return new docx.TableCell({
                children: [new docx.Paragraph({
                  children: [new docx.TextRun({ text: String(cell), size: 19, color: COLORS.text, font: "맑은 고딕" })],
                  alignment: align
                })],
                shading: isEven ? { fill: COLORS.borderLight } : { fill: COLORS.white },
                verticalAlign: docx.VerticalAlign.CENTER,
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                borders: {
                  top: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border },
                  bottom: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border },
                  left: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border },
                  right: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border }
                }
              });
            })
          }));
        }
        children.push(new docx.Table({
          rows: tableRows,
          width: { size: 100, type: docx.WidthType.PERCENTAGE }
        }));
        children.push(new docx.Paragraph({ spacing: { after: 200 } }));
        break;

      case "image":
        if (el.path && fs.existsSync(el.path)) {
          var imgBuffer = fs.readFileSync(el.path);
          children.push(new docx.Paragraph({
            children: [new docx.ImageRun({
              data: imgBuffer,
              transformation: { width: el.width || 550, height: el.height || 340 },
              type: "png"
            })],
            alignment: docx.AlignmentType.CENTER,
            spacing: { before: 160, after: 60 }
          }));
          if (el.caption) {
            children.push(new docx.Paragraph({
              children: [new docx.TextRun({ text: el.caption, size: 18, color: COLORS.muted, italics: true, font: "맑은 고딕" })],
              alignment: docx.AlignmentType.CENTER,
              spacing: { after: 200 }
            }));
          } else {
            children.push(new docx.Paragraph({ spacing: { after: 160 } }));
          }
        }
        break;

      case "separator":
        children.push(new docx.Paragraph({
          border: { top: { style: docx.BorderStyle.SINGLE, size: 4, color: COLORS.border } },
          spacing: { before: 500, after: 60 }
        }));
        break;
    }
  }

  // === DISCLAIMER (same as report_tool.js) ===
  children.push(new docx.Paragraph({
    border: { top: { style: docx.BorderStyle.SINGLE, size: 4, color: COLORS.border } },
    spacing: { before: 500, after: 60 }
  }));
  children.push(new docx.Paragraph({
    children: [new docx.TextRun({ text: "DISCLAIMER", bold: true, size: 14, color: COLORS.muted, font: "맑은 고딕" })],
    spacing: { after: 40 }
  }));
  children.push(new docx.Paragraph({
    children: [new docx.TextRun({
      text: "This report was automatically generated by AI Agent. Data analysis, chart visualization, and document formatting were performed without human intervention. Please verify key figures before making business decisions.",
      size: 16, color: COLORS.muted, italics: true, font: "맑은 고딕"
    })],
    spacing: { after: 100 }
  }));

  return children;
}

// --- Generate .docx file ---

async function render(state, skipClose, noPreview) {
  // Close Word doc first to release file lock (skip on init or no-preview)
  if (!skipClose && !noPreview) closeInWord();
  var reportTitle = state.title || "Report";
  var footerPrefix = state.footerText ? state.footerText + "  |  " : "Confidential  |  ";

  var doc = new docx.Document({
    styles: {
      default: {
        document: {
          run: { font: "맑은 고딕", size: 22, color: COLORS.text }
        }
      }
    },
    sections: [{
      properties: {
        page: { margin: { top: 1200, right: 1200, bottom: 1200, left: 1200 } }
      },
      headers: {
        default: new docx.Header({
          children: [new docx.Paragraph({
            children: [new docx.TextRun({
              text: state.headerText || reportTitle,
              size: 16, color: COLORS.muted, font: "맑은 고딕"
            })],
            alignment: docx.AlignmentType.RIGHT,
            border: { bottom: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border } },
            spacing: { after: 200 }
          })]
        })
      },
      footers: {
        default: new docx.Footer({
          children: [new docx.Paragraph({
            children: [
              new docx.TextRun({ text: footerPrefix, size: 14, color: COLORS.muted, font: "맑은 고딕" }),
              new docx.TextRun({ text: "Page ", size: 14, color: COLORS.muted, font: "맑은 고딕" }),
              new docx.SimpleField("PAGE"),
              new docx.TextRun({ text: " of ", size: 14, color: COLORS.muted, font: "맑은 고딕" }),
              new docx.SimpleField("NUMPAGES")
            ],
            alignment: docx.AlignmentType.CENTER,
            border: { top: { style: docx.BorderStyle.SINGLE, size: 1, color: COLORS.border } },
            spacing: { before: 200 }
          })]
        })
      },
      children: buildChildren(state)
    }]
  });

  var buffer = await docx.Packer.toBuffer(doc);
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(PREVIEW_PATH, buffer);
  return buffer.length;
}

// --- COM: seamless document refresh in Word ---
// ScreenUpdating=false freezes display, so close+open looks instant

function closeInWord() {
  try {
    var word = new winax.Object("Word.Application", { activate: true });
    word.ScreenUpdating = false; // freeze screen
    try { word.ActiveDocument.Close(0); } catch (e) {}
  } catch (e) {}
}

function openInWord() {
  var absPath = pathModule.resolve(PREVIEW_PATH);
  try {
    var word = new winax.Object("Word.Application", { activate: true });
    word.Documents.Open(absPath);
    word.ScreenUpdating = true; // unfreeze - user sees instant content swap
  } catch (e) {
    try {
      var word2 = new winax.Object("Word.Application");
      word2.Visible = true;
      word2.Documents.Open(absPath);
    } catch (e2) {
      console.error("WARNING: Could not open in Word");
    }
  }
}

// --- Commands ---

async function cmdInit(args) {
  var data;
  try { data = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON"); process.exit(1);
  }
  var state = {
    title: data.title || "", subtitle: data.subtitle || "",
    date: data.date || "", author: data.author || "",
    headerText: "", footerText: "", elements: []
  };
  saveState(state);
  var size = await render(state, true); // skipClose on init
  if (!args.noPreview) openInWord();
  console.log("OK: init - " + state.title + " (" + size + " bytes)");
}

async function cmdAddHeading(args) {
  var state = loadState();
  state.elements.push({ type: "heading", text: args.text, num: args.num || 0 });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: heading - " + args.text);
}

async function cmdAddText(args) {
  var state = loadState();
  state.elements.push({ type: "text", text: args.text });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: text (" + args.text.length + " chars)");
}

async function cmdAddKpi(args) {
  var kpis;
  try { kpis = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON"); process.exit(1);
  }
  var state = loadState();
  state.elements.push({ type: "kpi", kpis: kpis });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: " + kpis.length + " KPI cards");
}

async function cmdAddCallout(args) {
  var state = loadState();
  state.elements.push({ type: "callout", text: args.text, label: args.label || "KEY INSIGHT" });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: callout - " + (args.label || "KEY INSIGHT"));
}

async function cmdAddTable(args) {
  var data;
  try { data = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON"); process.exit(1);
  }
  var state = loadState();
  state.elements.push({ type: "table", headers: data.headers, rows: data.rows });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: table (" + (data.rows.length + 1) + "x" + data.headers.length + ")");
}

async function cmdAddBullets(args) {
  var items;
  try { items = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON"); process.exit(1);
  }
  var state = loadState();
  state.elements.push({ type: "bullets", items: items });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: " + items.length + " bullets");
}

async function cmdAddImage(args) {
  var imgPath = pathModule.resolve(args.path);
  if (!fs.existsSync(imgPath)) {
    console.error("ERROR: Image not found - " + imgPath); process.exit(1);
  }
  var state = loadState();
  state.elements.push({
    type: "image", path: imgPath,
    width: args.width || 550, height: args.height || 340,
    caption: args.caption || ""
  });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: image - " + pathModule.basename(imgPath));
}

async function cmdAddSeparator(args) {
  var state = loadState();
  state.elements.push({ type: "separator" });
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: separator");
}

async function cmdSetHeaderFooter(args) {
  var data;
  try { data = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON"); process.exit(1);
  }
  var state = loadState();
  if (data.header !== undefined) state.headerText = data.header;
  if (data.footer !== undefined) state.footerText = data.footer;
  saveState(state);
  var size = await render(state, false, args.noPreview);
  if (!args.noPreview) openInWord();
  console.log("OK: header/footer");
}

async function cmdSave(args) {
  var state = loadState();
  await render(state);
  var targetPath = pathModule.resolve(args.path);
  var dir = pathModule.dirname(targetPath);
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  fs.copyFileSync(PREVIEW_PATH, targetPath);
  console.log("OK: saved - " + targetPath);
}

async function cmdSavePdf(args) {
  var targetPath = pathModule.resolve(args.path);
  var dir = pathModule.dirname(targetPath);
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  try {
    var word = new winax.Object("Word.Application", { activate: true });
    word.ActiveDocument.SaveAs2(targetPath, 17);
    console.log("OK: pdf - " + targetPath);
  } catch (e) {
    console.error("ERROR: " + e.message); process.exit(1);
  }
}

// --- Arg parsing ---

function parseArgs(argv) {
  var args = {
    command: null, text: null, delay: 0,
    json: null, path: null, width: null, height: null,
    num: 0, label: null, caption: null, noPreview: false,
  };
  var i = 2;
  var positionals = [];
  if (argv[i] && !argv[i].startsWith("-")) {
    args.command = argv[i]; i++;
  }
  while (i < argv.length) {
    if (argv[i].startsWith("--")) {
      switch (argv[i]) {
        case "--delay": args.delay = parseInt(argv[++i], 10); break;
        case "--json": args.json = argv[++i]; break;
        case "--width": args.width = parseInt(argv[++i], 10); break;
        case "--height": args.height = parseInt(argv[++i], 10); break;
        case "--num": args.num = parseInt(argv[++i], 10); break;
        case "--label": args.label = argv[++i]; break;
        case "--caption": args.caption = argv[++i]; break;
        case "--no-preview": args.noPreview = true; break;
        default: break;
      }
    } else {
      positionals.push(argv[i]);
    }
    i++;
  }

  if (args.command === "add-heading" || args.command === "add-text" || args.command === "add-callout") {
    args.text = positionals[0] || "";
  } else if (args.command === "add-image" || args.command === "save" || args.command === "save-pdf") {
    args.path = positionals[0] || "";
  }

  return args;
}

// --- Main ---

async function main() {
  var args = parseArgs(process.argv);
  if (!args.command) {
    console.log("Usage: node word_live_tool.js <command> [options]");
    console.log("Commands: init, add-heading, add-text, add-kpi, add-callout,");
    console.log("         add-table, add-bullets, add-image, add-separator,");
    console.log("         set-header-footer, save, save-pdf");
    process.exit(1);
  }

  var cmds = {
    init: cmdInit, "add-heading": cmdAddHeading, "add-text": cmdAddText,
    "add-kpi": cmdAddKpi, "add-callout": cmdAddCallout, "add-table": cmdAddTable,
    "add-bullets": cmdAddBullets, "add-image": cmdAddImage, "add-separator": cmdAddSeparator,
    "set-header-footer": cmdSetHeaderFooter, save: cmdSave, "save-pdf": cmdSavePdf,
  };

  var fn = cmds[args.command];
  if (!fn) {
    console.error("ERROR: Unknown command '" + args.command + "'"); process.exit(1);
  }
  await fn(args);
}

main().catch(function (e) { console.error("ERROR: " + e.message); process.exit(1); });
