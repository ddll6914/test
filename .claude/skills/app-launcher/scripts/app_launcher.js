/**
 * App Launcher - Open Windows apps at specific screen positions
 *
 * Usage:
 *   node app_launcher.js open --app excel [--position left]
 *   node app_launcher.js open --app word [--position right]
 *   node app_launcher.js open --app powerpoint [--position full]
 *   node app_launcher.js open --app excel --x 0 --y 0 --width 960 --height 1080
 *   node app_launcher.js list
 *   node app_launcher.js close --app excel
 *
 * Positions:
 *   left, right, full, topleft, topright, botleft, botright
 *
 * Exit codes:
 *   0 - Success
 *   1 - Error
 */

const koffi = require("koffi");
const { execSync, spawn } = require("child_process");
const fs = require("fs");
const path = require("path");

// --- Win32 API bindings via koffi ---
const user32 = koffi.load("user32.dll");
const RECT = koffi.struct("RECT", {
  left: "long",
  top: "long",
  right: "long",
  bottom: "long",
});

const FindWindowW = user32.func("FindWindowW", "int", ["str16", "str16"]);
const ShowWindow = user32.func("ShowWindow", "bool", ["int", "int"]);
const MoveWindow = user32.func("MoveWindow", "bool", ["int", "int", "int", "int", "int", "bool"]);
const SetForegroundWindow = user32.func("SetForegroundWindow", "bool", ["int"]);
const GetSystemMetrics = user32.func("GetSystemMetrics", "int", ["int"]);
const SystemParametersInfoW = user32.func("SystemParametersInfoW", "bool", ["uint", "uint", koffi.out(koffi.pointer(RECT)), "uint"]);
const IsWindowVisible = user32.func("IsWindowVisible", "bool", ["int"]);
const GetWindowTextW = user32.func("GetWindowTextW", "int", ["int", "uint8 *", "int"]);
const GetWindowTextLengthW = user32.func("GetWindowTextLengthW", "int", ["int"]);
const GetWindowRect = user32.func("GetWindowRect", "bool", ["int", koffi.out(koffi.pointer(RECT))]);

// EnumWindows callback
const WNDENUMPROC = koffi.proto("WNDENUMPROC", "bool", ["int", "int64"]);
const EnumWindows = user32.func("EnumWindows", "bool", [koffi.pointer(WNDENUMPROC), "int64"]);

// Constants
var SW_SHOW = 5;
var SW_MAXIMIZE = 3;
var SW_RESTORE = 9;

// App registry
var APP_REGISTRY = {
  excel: {
    paths: [
      "C:\\Program Files\\Microsoft Office\\root\\Office16\\EXCEL.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\EXCEL.EXE",
      "C:\\Program Files\\Microsoft Office\\Office16\\EXCEL.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\Office16\\EXCEL.EXE",
    ],
    process: "EXCEL.EXE",
    classHint: "XLMAIN",
    comProg: "Excel.Application",
    launchFlags: ["/e"],
  },
  word: {
    paths: [
      "C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\WINWORD.EXE",
      "C:\\Program Files\\Microsoft Office\\Office16\\WINWORD.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\Office16\\WINWORD.EXE",
    ],
    process: "WINWORD.EXE",
    classHint: "OpusApp",
    comProg: "Word.Application",
    launchFlags: ["/w"],
  },
  powerpoint: {
    paths: [
      "C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\POWERPNT.EXE",
      "C:\\Program Files\\Microsoft Office\\Office16\\POWERPNT.EXE",
      "C:\\Program Files (x86)\\Microsoft Office\\Office16\\POWERPNT.EXE",
    ],
    process: "POWERPNT.EXE",
    classHint: "PPTFrameClass",
    comProg: "PowerPoint.Application",
    launchFlags: ["/B"],
  },
  notepad: {
    paths: ["C:\\Windows\\System32\\notepad.exe"],
    process: "notepad.exe",
    classHint: "Notepad",
    comProg: null,
    launchFlags: [],
  },
};

// --- Helpers ---

function sleep(ms) {
  var end = Date.now() + ms;
  while (Date.now() < end) { /* busy wait */ }
}

function getScreenSize() {
  return { w: GetSystemMetrics(0), h: GetSystemMetrics(1) };
}

function getTaskbarHeight() {
  var rect = {};
  SystemParametersInfoW(0x0030, 0, rect, 0);
  var screenH = GetSystemMetrics(1);
  return screenH - rect.bottom;
}

function calcPosition(name) {
  var screen = getScreenSize();
  var tb = getTaskbarHeight();
  var workH = screen.h - tb;
  var sw = screen.w;
  var positions = {
    left: [0, 0, sw / 2 | 0, workH],
    right: [sw / 2 | 0, 0, sw / 2 | 0, workH],
    full: [0, 0, sw, workH],
    topleft: [0, 0, sw / 2 | 0, workH / 2 | 0],
    topright: [sw / 2 | 0, 0, sw / 2 | 0, workH / 2 | 0],
    botleft: [0, workH / 2 | 0, sw / 2 | 0, workH / 2 | 0],
    botright: [sw / 2 | 0, workH / 2 | 0, sw / 2 | 0, workH / 2 | 0],
  };
  return positions[name] || null;
}

function findExe(appName) {
  var app = APP_REGISTRY[appName.toLowerCase()];
  if (!app) {
    console.error("ERROR: Unknown app '" + appName + "'. Known: " + Object.keys(APP_REGISTRY).join(", "));
    process.exit(1);
  }
  for (var i = 0; i < app.paths.length; i++) {
    if (fs.existsSync(app.paths[i])) return app.paths[i];
  }
  // Fallback: where command
  try {
    var result = execSync("where " + app.process, { encoding: "utf-8", timeout: 5000 });
    var lines = result.trim().split("\n");
    if (lines[0]) return lines[0].trim();
  } catch (e) { /* ignore */ }
  console.error("ERROR: " + appName + " executable not found");
  process.exit(1);
}

function findWindow(appName) {
  var app = APP_REGISTRY[appName.toLowerCase()];
  if (!app) return 0;

  // Strategy 1: Find by class name
  var hwnd = FindWindowW(app.classHint, null);
  if (hwnd) return hwnd;

  // Strategy 2: Enumerate windows
  var found = 0;
  var searchName = app.process.toLowerCase().replace(".exe", "");
  var searchApp = appName.toLowerCase();

  var callback = koffi.register(function (h, lParam) {
    if (IsWindowVisible(h)) {
      var len = GetWindowTextLengthW(h);
      if (len > 0 && len < 255) {
        var textBuf = Buffer.alloc((len + 1) * 2);
        GetWindowTextW(h, textBuf, len + 1);
        var title = textBuf.toString("utf16le").replace(/\0+$/, "").toLowerCase();
        if (title.includes(searchName) || title.includes(searchApp)) {
          found = h;
          return false; // stop enumeration
        }
      }
    }
    return true;
  }, koffi.pointer(WNDENUMPROC));

  EnumWindows(callback, 0);
  koffi.unregister(callback);
  return found;
}

function isProcessRunning(processName) {
  try {
    var output = execSync('tasklist /FI "IMAGENAME eq ' + processName + '"', {
      encoding: "utf-8", timeout: 5000,
    });
    return output.toLowerCase().includes(processName.toLowerCase());
  } catch (e) {
    return false;
  }
}

// --- Commands ---

function cmdOpen(args) {
  var appName = args.app.toLowerCase();
  var app = APP_REGISTRY[appName];
  if (!app) {
    console.error("ERROR: Unknown app '" + appName + "'. Known: " + Object.keys(APP_REGISTRY).join(", "));
    process.exit(1);
  }

  var alreadyRunning = isProcessRunning(app.process);

  if (!alreadyRunning) {
    var exePath = findExe(appName);
    console.log("[LAUNCH] Starting " + appName + ": " + exePath);
    var cmdArgs = [exePath].concat(app.launchFlags);
    spawn(cmdArgs[0], cmdArgs.slice(1), { detached: true, stdio: "ignore" }).unref();

    // Wait for window
    var hwnd = 0;
    for (var i = 0; i < 20; i++) {
      sleep(500);
      hwnd = findWindow(appName);
      if (hwnd) break;
    }
    if (!hwnd) {
      console.log("WARNING: " + appName + " launched but window not detected after 10s");
    }
  } else {
    console.log("[LAUNCH] " + appName + " already running");
  }

  if (!alreadyRunning) sleep(4000);

  var hwnd = findWindow(appName);
  if (!hwnd) {
    console.error("ERROR: Could not find " + appName + " window");
    process.exit(1);
  }

  // Calculate position
  var x, y, w, h;
  if (args.position) {
    var rect = calcPosition(args.position);
    if (!rect) {
      console.error("ERROR: Unknown position '" + args.position + "'");
      process.exit(1);
    }
    x = rect[0]; y = rect[1]; w = rect[2]; h = rect[3];
  } else if (args.x != null && args.y != null && args.width && args.height) {
    x = args.x; y = args.y; w = args.width; h = args.height;
  } else {
    var rect = calcPosition("left");
    x = rect[0]; y = rect[1]; w = rect[2]; h = rect[3];
  }

  if (args.position === "full") {
    ShowWindow(hwnd, SW_MAXIMIZE);
    console.log("OK: " + appName + " maximized (full screen)");
  } else {
    // Office apps change their own window position for ~10s after launch.
    // Monitor and correct position for the full startup period (never early-break).
    ShowWindow(hwnd, SW_RESTORE);
    sleep(300);
    MoveWindow(hwnd, x, y, w, h, true);
    var guardCount = alreadyRunning ? 0 : 15;
    for (var retry = 0; retry < guardCount; retry++) {
      sleep(1000);
      // Use FindWindowW only (avoid repeated EnumWindows callback which can segfault)
      var newHwnd = FindWindowW(app.classHint, null);
      if (newHwnd) hwnd = newHwnd;
      var rc = {};
      GetWindowRect(hwnd, rc);
      if (rc.left !== x || rc.top !== y || Math.abs(rc.right - rc.left - w) > 10) {
        ShowWindow(hwnd, SW_RESTORE);
        sleep(100);
        MoveWindow(hwnd, x, y, w, h, true);
      }
    }
    console.log("OK: " + appName + " positioned at (" + x + "," + y + ") size " + w + "x" + h);
  }

  SetForegroundWindow(hwnd);
}

function cmdList() {
  var screen = getScreenSize();
  var tb = getTaskbarHeight();
  console.log("Screen: " + screen.w + "x" + screen.h + " (taskbar: " + tb + "px)");
  console.log("Work area: " + screen.w + "x" + (screen.h - tb));
  console.log("");
  console.log("Available apps:");
  var names = Object.keys(APP_REGISTRY);
  for (var i = 0; i < names.length; i++) {
    var name = names[i];
    var info = APP_REGISTRY[name];
    var running = isProcessRunning(info.process);
    var hwnd = running ? findWindow(name) : 0;
    var status = running ? "RUNNING" : "not running";
    if (hwnd) status += " (hwnd=" + hwnd + ")";
    console.log("  " + name.padEnd(12) + " - " + status);
  }
}

function cmdClose(args) {
  var appName = args.app.toLowerCase();
  var app = APP_REGISTRY[appName];
  if (!app) {
    console.error("ERROR: Unknown app '" + appName + "'");
    process.exit(1);
  }

  // For Office apps: use COM via winax to close without save dialog
  if (app.comProg) {
    try {
      var winax = require("winax");
      var closed = 0;
      for (var attempt = 0; attempt < 5; attempt++) {
        try {
          var comApp = new winax.Object(app.comProg, { activate: true });
          comApp.DisplayAlerts = false;
          if (appName === "word") {
            comApp.Quit(0); // wdDoNotSaveChanges
          } else {
            comApp.Quit();
          }
          closed++;
          sleep(500);
        } catch (e) {
          break;
        }
      }
      if (closed > 0) {
        // Verify process is gone
        sleep(1000);
        if (isProcessRunning(app.process)) {
          try {
            execSync("taskkill /F /IM " + app.process, { encoding: "utf-8" });
            console.log("OK: " + appName + " force-killed (COM quit left ghost process)");
          } catch (e) { /* ignore */ }
        } else {
          console.log("OK: " + appName + " closed via COM (no save dialog)");
        }
        return;
      }
    } catch (e) {
      // Fall through to WM_CLOSE
    }
  }

  // Fallback: WM_CLOSE via PostMessage
  var PostMessageW = user32.func("PostMessageW", "bool", ["int", "uint", "int", "int"]);
  var hwnd = findWindow(appName);
  if (hwnd) {
    PostMessageW(hwnd, 0x0010, 0, 0); // WM_CLOSE
    console.log("OK: Sent close to " + appName);
  } else {
    console.log(appName + " window not found (may not be running)");
  }
}

// --- Arg parsing ---

function parseArgs(argv) {
  var args = { command: null, app: null, position: null, x: null, y: null, width: null, height: null };
  var i = 2; // skip node, script
  if (argv[i] && !argv[i].startsWith("-")) {
    args.command = argv[i];
    i++;
  }
  while (i < argv.length) {
    switch (argv[i]) {
      case "--app": args.app = argv[++i]; break;
      case "--position": args.position = argv[++i]; break;
      case "--x": args.x = parseInt(argv[++i], 10); break;
      case "--y": args.y = parseInt(argv[++i], 10); break;
      case "--width": args.width = parseInt(argv[++i], 10); break;
      case "--height": args.height = parseInt(argv[++i], 10); break;
      default: break;
    }
    i++;
  }
  return args;
}

// --- Main ---

function main() {
  var args = parseArgs(process.argv);

  if (!args.command) {
    console.log("Usage:");
    console.log("  node app_launcher.js open --app excel [--position left]");
    console.log("  node app_launcher.js list");
    console.log("  node app_launcher.js close --app excel");
    console.log("");
    console.log("Positions: left, right, full, topleft, topright, botleft, botright");
    process.exit(1);
  }

  switch (args.command) {
    case "open": cmdOpen(args); break;
    case "list": cmdList(); break;
    case "close": cmdClose(args); break;
    default:
      console.error("ERROR: Unknown command '" + args.command + "'");
      process.exit(1);
  }
}

main();
