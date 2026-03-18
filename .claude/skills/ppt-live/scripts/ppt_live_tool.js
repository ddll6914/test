/**
 * PowerPoint Live Tool - winax COM Automation
 * Already open MS PowerPoint instance control (real-time slide editing)
 *
 * Usage:
 *   node ppt_live_tool.js connect
 *   node ppt_live_tool.js new
 *   node ppt_live_tool.js add-slide --layout title --title "Title" --subtitle "Subtitle"
 *   node ppt_live_tool.js add-slide --layout content --title "Title" --body "Bullet1\nBullet2"
 *   node ppt_live_tool.js add-slide --layout content --title "Title" --image "chart.png"
 *   node ppt_live_tool.js add-slides --json '[{"title":"..","body":".."}]' [--delay 500]
 *   node ppt_live_tool.js save "output.pptx"
 *
 * Exit codes:
 *   0 - Success
 *   1 - Error
 */

var winax = require("winax");
var fs = require("fs");
var pathModule = require("path");

// PowerPoint layout constants
var PP_LAYOUT_TITLE = 1;
var PP_LAYOUT_TEXT = 2;
var PP_LAYOUT_TITLE_ONLY = 11;
var PP_LAYOUT_BLANK = 12;

// Design color palette (BGR format)
var COLOR_PRIMARY = 0xEB6325;
var COLOR_PRIMARY_DARK = 0xC44E1A;
var COLOR_WHITE = 0xFFFFFF;
var COLOR_DARK = 0x333333;
var COLOR_LIGHT_BG = 0xFFF5EE;
var COLOR_GRAY = 0x666666;

// Alignment
var PP_ALIGN_LEFT = 1;
var PP_ALIGN_CENTER = 2;
var PP_ALIGN_RIGHT = 3;

function sleep(ms) {
  var end = Date.now() + ms;
  while (Date.now() < end) { /* busy wait */ }
}

function getPpt() {
  try {
    return new winax.Object("PowerPoint.Application", { activate: true });
  } catch (e) {
    try {
      var ppt = new winax.Object("PowerPoint.Application");
      ppt.Visible = true;
      return ppt;
    } catch (e2) {
      console.error("ERROR: PowerPoint is not running. Please open PowerPoint first.");
      process.exit(1);
    }
  }
}

function deleteBlankSlides(pres) {
  for (var i = pres.Slides.Count; i >= 1; i--) {
    var slide = pres.Slides.Item(i);
    var hasContent = false;
    for (var j = 1; j <= slide.Shapes.Count; j++) {
      var shape = slide.Shapes.Item(j);
      try {
        if (shape.HasTextFrame && shape.TextFrame.TextRange.Text.trim()) {
          hasContent = true;
          break;
        }
      } catch (e) { /* */ }
    }
    if (!hasContent) slide.Delete();
  }
}

function getPres(ppt) {
  var pres;
  try {
    pres = ppt.ActivePresentation;
    if (pres) { deleteBlankSlides(pres); return pres; }
  } catch (e) { /* */ }
  pres = ppt.Presentations.Add();
  deleteBlankSlides(pres);
  return pres;
}

function layoutCode(name) {
  var mapping = {
    title: PP_LAYOUT_TITLE,
    content: PP_LAYOUT_TEXT,
    titleonly: PP_LAYOUT_TITLE_ONLY,
    blank: PP_LAYOUT_BLANK,
  };
  return mapping[name.toLowerCase()] || PP_LAYOUT_TEXT;
}

function styleTitleSlide(slide, pres) {
  var sw = pres.PageSetup.SlideWidth;
  var sh = pres.PageSetup.SlideHeight;

  slide.FollowMasterBackground = false;

  // Gradient background (dark blue to primary blue)
  var bg = slide.Background.Fill;
  bg.TwoColorGradient(1, 1); // msoGradientHorizontal, variant 1
  bg.GradientStops.Item(1).Color.RGB = 0xC44E1A; // darker blue (BGR)
  bg.GradientStops.Item(2).Color.RGB = COLOR_PRIMARY;

  // Left accent bar
  try {
    var bar = slide.Shapes.AddShape(1, 0, 0, 12, sh); // msoShapeRectangle
    bar.Fill.Solid();
    bar.Fill.ForeColor.RGB = 0x00D4FF; // bright cyan accent (BGR)
    bar.Line.Visible = false;
  } catch (e) { /* */ }

  // Bottom decorative strip
  try {
    var strip = slide.Shapes.AddShape(1, 0, sh - 8, sw, 8);
    strip.Fill.Solid();
    strip.Fill.ForeColor.RGB = 0x00D4FF;
    strip.Line.Visible = false;
  } catch (e) { /* */ }

  // Title text styling
  try {
    var titleShape = slide.Shapes.Title;
    titleShape.Top = sh * 0.28;
    titleShape.Left = sw * 0.08;
    titleShape.Width = sw * 0.84;
    var tr = titleShape.TextFrame.TextRange;
    tr.Font.Color.RGB = COLOR_WHITE;
    tr.Font.Size = 40;
    tr.Font.Bold = true;
    tr.Font.Name = "Malgun Gothic";
    tr.ParagraphFormat.Alignment = PP_ALIGN_LEFT;
    titleShape.TextFrame.TextRange.Font.Shadow.Visible = true;
    titleShape.TextFrame.TextRange.Font.Shadow.Transparency = 0.6;
    titleShape.TextFrame.TextRange.Font.Shadow.Size = 1;
    titleShape.TextFrame.TextRange.Font.Shadow.OffsetX = 2;
    titleShape.TextFrame.TextRange.Font.Shadow.OffsetY = 2;
  } catch (e) { /* */ }

  // Accent line between title and subtitle
  try {
    var line = slide.Shapes.AddLine(sw * 0.08, sh * 0.55, sw * 0.35, sh * 0.55);
    line.Line.ForeColor.RGB = 0x00D4FF;
    line.Line.Weight = 3;
  } catch (e) { /* */ }

  // Subtitle styling
  try {
    var subShape = slide.Shapes.Placeholders.Item(2);
    subShape.Top = sh * 0.58;
    subShape.Left = sw * 0.08;
    subShape.Width = sw * 0.84;
    var sr = subShape.TextFrame.TextRange;
    sr.Font.Color.RGB = 0xFFDDCC; // light warm white (BGR)
    sr.Font.Size = 18;
    sr.Font.Bold = false;
    sr.Font.Name = "Malgun Gothic";
    sr.ParagraphFormat.Alignment = PP_ALIGN_LEFT;
  } catch (e) { /* */ }
}

function styleContentSlide(slide, pres) {
  var sw = pres.PageSetup.SlideWidth;
  var sh = pres.PageSetup.SlideHeight;

  // Clean white background
  slide.FollowMasterBackground = false;
  var bg = slide.Background.Fill;
  bg.Solid();
  bg.ForeColor.RGB = 0xFAFAFA; // very light gray

  // Top accent bar (full width, thin)
  try {
    var topBar = slide.Shapes.AddShape(1, 0, 0, sw, 6);
    topBar.Fill.Solid();
    topBar.Fill.ForeColor.RGB = COLOR_PRIMARY;
    topBar.Line.Visible = false;
  } catch (e) { /* */ }

  // Left color accent stripe
  try {
    var leftStripe = slide.Shapes.AddShape(1, 0, 0, 6, sh);
    leftStripe.Fill.Solid();
    leftStripe.Fill.ForeColor.RGB = 0x00D4FF; // cyan accent
    leftStripe.Line.Visible = false;
  } catch (e) { /* */ }

  // Title area with background highlight
  try {
    var titleShape = slide.Shapes.Title;
    titleShape.Top = 30;
    titleShape.Left = sw * 0.06;
    titleShape.Width = sw * 0.88;
    titleShape.Height = 56;

    var tr = titleShape.TextFrame.TextRange;
    tr.Font.Color.RGB = COLOR_PRIMARY;
    tr.Font.Size = 28;
    tr.Font.Bold = true;
    tr.Font.Name = "Malgun Gothic";
    tr.ParagraphFormat.Alignment = PP_ALIGN_LEFT;

    // Underline bar below title
    var titleBottom = titleShape.Top + titleShape.Height + 2;
    var mainLine = slide.Shapes.AddLine(sw * 0.06, titleBottom, sw * 0.5, titleBottom);
    mainLine.Line.ForeColor.RGB = COLOR_PRIMARY;
    mainLine.Line.Weight = 3;

    var accentLine = slide.Shapes.AddLine(sw * 0.5, titleBottom, sw * 0.6, titleBottom);
    accentLine.Line.ForeColor.RGB = 0x00D4FF;
    accentLine.Line.Weight = 3;
  } catch (e) { /* */ }

  // Body text styling
  try {
    var bodyShape = slide.Shapes.Placeholders.Item(2);
    bodyShape.Top = 110;
    bodyShape.Left = sw * 0.08;
    bodyShape.Width = sw * 0.84;
    bodyShape.Height = sh - 160;

    var tf = bodyShape.TextFrame;
    tf.TextRange.Font.Color.RGB = COLOR_DARK;
    tf.TextRange.Font.Size = 20;
    tf.TextRange.Font.Name = "Malgun Gothic";
    tf.TextRange.ParagraphFormat.SpaceAfter = 14;
    tf.TextRange.ParagraphFormat.SpaceBefore = 4;
    tf.TextRange.ParagraphFormat.Alignment = PP_ALIGN_LEFT;

    // Style bullets with accent color
    try {
      var paraCount = tf.TextRange.Paragraphs().Count;
      for (var i = 1; i <= paraCount; i++) {
        var para = tf.TextRange.Paragraphs(i);
        para.Font.Color.RGB = COLOR_DARK;
        para.Font.Size = 20;
        if (para.ParagraphFormat.Bullet.Visible) {
          para.ParagraphFormat.Bullet.Font.Color.RGB = COLOR_PRIMARY;
          para.ParagraphFormat.Bullet.Font.Size = 22;
        }
      }
    } catch (e2) { /* */ }
  } catch (e) { /* */ }

  // Footer bar
  try {
    var footerBar = slide.Shapes.AddShape(1, 0, sh - 28, sw, 28);
    footerBar.Fill.Solid();
    footerBar.Fill.ForeColor.RGB = 0xF0F0F0;
    footerBar.Line.Visible = false;

    // Slide number
    var slideNum = slide.SlideIndex;
    var numTxt = slide.Shapes.AddTextbox(1, sw - 70, sh - 26, 60, 22);
    numTxt.TextFrame.TextRange.Text = String(slideNum);
    numTxt.TextFrame.TextRange.Font.Color.RGB = COLOR_GRAY;
    numTxt.TextFrame.TextRange.Font.Size = 10;
    numTxt.TextFrame.TextRange.Font.Name = "Malgun Gothic";
    numTxt.TextFrame.TextRange.ParagraphFormat.Alignment = PP_ALIGN_RIGHT;
  } catch (e) { /* */ }
}

function createSlide(pres, layoutName, opts) {
  opts = opts || {};
  var layout = layoutCode(layoutName);
  var slideIndex = pres.Slides.Count + 1;
  var slide = pres.Slides.Add(slideIndex, layout);

  if (opts.title) {
    try { slide.Shapes.Title.TextFrame.TextRange.Text = opts.title; } catch (e) { /* */ }
  }

  if (opts.subtitle && layout === PP_LAYOUT_TITLE) {
    try { slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = opts.subtitle; } catch (e) { /* */ }
  }

  if (opts.body && layout === PP_LAYOUT_TEXT) {
    try {
      var tf = slide.Shapes.Placeholders.Item(2).TextFrame;
      tf.TextRange.Text = opts.body.replace(/\\n/g, "\n");
    } catch (e) { /* */ }
  }

  if (layout === PP_LAYOUT_TITLE) {
    styleTitleSlide(slide, pres);
  } else if (layout === PP_LAYOUT_TEXT || layout === PP_LAYOUT_TITLE_ONLY) {
    styleContentSlide(slide, pres);
  }

  if (opts.image) {
    var imgPath = pathModule.resolve(opts.image);
    if (fs.existsSync(imgPath)) {
      var sw = pres.PageSetup.SlideWidth;
      var sh = pres.PageSetup.SlideHeight;
      var maxW = sw * 0.8;
      var maxH = sh * 0.5;
      var left = sw * 0.1;
      var top = sh * 0.35;

      var shape = slide.Shapes.AddPicture(imgPath, false, true, left, top, maxW, maxH);
      shape.LockAspectRatio = true;
      if (shape.Width > maxW) shape.Width = maxW;
      if (shape.Height > maxH) shape.Height = maxH;
      shape.Left = (sw - shape.Width) / 2;
      shape.Top = top;
    }
  }

  return slideIndex;
}

// --- Commands ---

function cmdConnect() {
  var ppt = getPpt();
  var presName, slideCount;
  try {
    var pres = ppt.ActivePresentation;
    presName = pres ? pres.Name : "(none)";
    slideCount = pres ? pres.Slides.Count : 0;
  } catch (e) {
    presName = "(none)";
    slideCount = 0;
  }
  console.log("OK: Connected to PowerPoint");
  console.log("  Presentation: " + presName);
  console.log("  Slides: " + slideCount);
}

function cmdNew() {
  var ppt = getPpt();
  var pres = ppt.Presentations.Add();
  console.log("OK: New presentation created - " + pres.Name);
}

function cmdAddSlide(args) {
  var ppt = getPpt();
  var pres = getPres(ppt);
  var layoutName = args.layout || "content";
  var idx = createSlide(pres, layoutName, {
    title: args.title,
    subtitle: args.subtitle,
    body: args.body,
    image: args.image,
  });
  if (args.delay > 0) sleep(args.delay);
  console.log("OK: Slide " + idx + " added (layout=" + layoutName + ", title=" + (args.title || "none") + ")");
}

function cmdAddSlides(args) {
  var ppt = getPpt();
  var pres = getPres(ppt);

  var slidesData;
  try { slidesData = JSON.parse(args.json); } catch (e) {
    console.error("ERROR: Invalid JSON - " + e.message);
    process.exit(1);
  }

  for (var i = 0; i < slidesData.length; i++) {
    var sd = slidesData[i];
    var layoutName = sd.layout || "content";
    var idx = createSlide(pres, layoutName, {
      title: sd.title,
      subtitle: sd.subtitle,
      body: sd.body,
      image: sd.image,
    });
    console.log("[" + (i + 1) + "/" + slidesData.length + "] Slide " + idx + " added - " + (sd.title || "untitled"));
    if (args.delay > 0 && i < slidesData.length - 1) sleep(args.delay);
  }

  console.log("OK: " + slidesData.length + " slides added");
}

function cmdSave(args) {
  var ppt = getPpt();
  var pres = getPres(ppt);
  var savePath = pathModule.resolve(args.path);
  var dir = pathModule.dirname(savePath);
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  pres.SaveAs(savePath);
  console.log("OK: Saved - " + savePath);
}

// --- Arg parsing ---

function parseArgs(argv) {
  var args = {
    command: null, layout: "content", title: null, subtitle: null,
    body: null, image: null, delay: 0, json: null, path: null,
  };
  var i = 2;
  var positionals = [];
  if (argv[i] && !argv[i].startsWith("-")) {
    args.command = argv[i]; i++;
  }
  while (i < argv.length) {
    if (argv[i].startsWith("--")) {
      switch (argv[i]) {
        case "--layout": args.layout = argv[++i]; break;
        case "--title": args.title = argv[++i]; break;
        case "--subtitle": args.subtitle = argv[++i]; break;
        case "--body": args.body = argv[++i]; break;
        case "--image": args.image = argv[++i]; break;
        case "--delay": args.delay = parseInt(argv[++i], 10); break;
        case "--json": args.json = argv[++i]; break;
        default: break;
      }
    } else {
      positionals.push(argv[i]);
    }
    i++;
  }

  if (args.command === "save") args.path = positionals[0] || "";
  return args;
}

// --- Main ---

function main() {
  var args = parseArgs(process.argv);
  if (!args.command) {
    console.log("Usage: node ppt_live_tool.js <command> [options]");
    console.log("Commands: connect, new, add-slide, add-slides, save");
    process.exit(1);
  }

  var cmds = {
    connect: cmdConnect,
    "new": cmdNew,
    "add-slide": cmdAddSlide,
    "add-slides": cmdAddSlides,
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
