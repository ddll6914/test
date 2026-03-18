/**
 * Gmail CLI - HTTP client for gmail_server.js
 *
 * Server mode (--open / --close):
 *   --setup              First-time Gmail login (direct Chrome, no server)
 *   --open               Start gmail_server.js in background + Chrome + Gmail
 *   --close              Shutdown Chrome + server
 *
 * Command mode (requires server running):
 *   --test               Check server health
 *   --list               List inbox emails (JSON)
 *   --read --index <N>   Read email detail at index N (JSON)
 *   --send --to <email> --subject <text> --body <text> [--cc <email>]
 */

const http = require("http");
const path = require("path");
const os = require("os");
const fs = require("fs");
const { spawn } = require("child_process");

var SERVER_PORT = 3101;
var SERVER_URL = "http://localhost:" + SERVER_PORT;
var DEBUG_PORT = 9222;

// --- Chrome path detection (for --setup only) ---
function findChromePath() {
  var candidates = {
    win32: [
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
      "C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe",
      path.join(os.homedir(), "AppData", "Local", "Google", "Chrome", "Application", "chrome.exe"),
    ],
    darwin: ["/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"],
    linux: ["/usr/bin/google-chrome", "/usr/bin/google-chrome-stable", "/usr/bin/chromium-browser"],
  };
  var paths = candidates[process.platform] || [];
  for (var i = 0; i < paths.length; i++) {
    if (fs.existsSync(paths[i])) return paths[i];
  }
  return null;
}

function getLocalProfileDir() {
  return path.join(__dirname, "..", "chrome_profile");
}

// --- Parse CLI args ---
function parseArgs(args) {
  var parsed = { to: "", subject: "", body: "", cc: "", index: 0, attachments: [] };
  var i = 0;
  while (i < args.length) {
    switch (args[i]) {
      case "--to": parsed.to = args[++i]; i++; break;
      case "--subject": parsed.subject = args[++i]; i++; break;
      case "--body": parsed.body = args[++i]; i++; break;
      case "--cc": parsed.cc = args[++i]; i++; break;
      case "--index": parsed.index = parseInt(args[++i], 10) || 0; i++; break;
      case "--attach": parsed.attachments.push(args[++i]); i++; break;
      default: i++;
    }
  }
  return parsed;
}

// =============================================
// HTTP helpers
// =============================================

function httpGet(urlPath) {
  return new Promise(function (resolve, reject) {
    var req = http.get(SERVER_URL + urlPath, function (res) {
      var chunks = [];
      res.on("data", function (chunk) { chunks.push(chunk); });
      res.on("end", function () {
        var body = Buffer.concat(chunks).toString();
        try { resolve({ status: res.statusCode, data: JSON.parse(body) }); }
        catch (e) { resolve({ status: res.statusCode, data: body }); }
      });
    });
    req.on("error", function (err) { reject(err); });
    req.setTimeout(60000, function () { req.destroy(); reject(new Error("Request timeout")); });
  });
}

function httpPost(urlPath, data) {
  return new Promise(function (resolve, reject) {
    var postData = JSON.stringify(data);
    var options = {
      hostname: "localhost",
      port: SERVER_PORT,
      path: urlPath,
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Content-Length": Buffer.byteLength(postData),
      },
    };
    var req = http.request(options, function (res) {
      var chunks = [];
      res.on("data", function (chunk) { chunks.push(chunk); });
      res.on("end", function () {
        var body = Buffer.concat(chunks).toString();
        try { resolve({ status: res.statusCode, data: JSON.parse(body) }); }
        catch (e) { resolve({ status: res.statusCode, data: body }); }
      });
    });
    req.on("error", function (err) { reject(err); });
    req.setTimeout(60000, function () { req.destroy(); reject(new Error("Request timeout")); });
    req.write(postData);
    req.end();
  });
}

// --- Wait for server to be ready ---
function waitForServer(timeout) {
  timeout = timeout || 30000;
  var start = Date.now();
  return new Promise(function (resolve, reject) {
    function attempt() {
      if (Date.now() - start > timeout) {
        return reject(new Error("Server startup timeout (" + timeout + "ms)"));
      }
      httpGet("/health")
        .then(function (res) {
          if (res.status === 200 && res.data && res.data.chrome) resolve(true);
          else setTimeout(attempt, 500);
        })
        .catch(function () { setTimeout(attempt, 500); });
    }
    attempt();
  });
}

// --- Check if server is already running ---
function checkServerRunning() {
  return httpGet("/health")
    .then(function (res) { return res.status === 200; })
    .catch(function () { return false; });
}

// =============================================
// SETUP: First-time login (direct Chrome, no server)
// =============================================
async function setup() {
  var puppeteer = require("puppeteer-core");
  var chromePath = findChromePath();
  if (!chromePath) { console.error("ERROR: Chrome not found."); process.exit(1); }

  var localProfileDir = getLocalProfileDir();
  console.log("[SETUP] Gmail login setup");
  console.log("[CHROME] Path: " + chromePath);
  console.log("[PROFILE] " + localProfileDir + "/Default");
  console.log("");
  console.log("=== Chrome will open with Gmail login page. ===");
  console.log("=== Please log in to your Gmail account.    ===");
  console.log("=== Close the browser when done.             ===");
  console.log("");

  var chromeArgs = [
    "--remote-debugging-port=" + DEBUG_PORT,
    "--user-data-dir=" + localProfileDir,
    "--profile-directory=Default",
    "--no-first-run",
    "--no-default-browser-check",
    "--disable-infobars",
    "--window-size=1200,900",
  ];

  var chromeProc = spawn(chromePath, chromeArgs, { detached: true, stdio: "ignore" });
  chromeProc.unref();

  // Wait for debug port
  var start = Date.now();
  while (Date.now() - start < 20000) {
    try {
      var res = await httpGetRaw("http://localhost:" + DEBUG_PORT + "/json/version");
      if (res) break;
    } catch (e) { /* retry */ }
    await new Promise(function (r) { setTimeout(r, 500); });
  }

  var browser = await puppeteer.connect({
    browserURL: "http://localhost:" + DEBUG_PORT,
    defaultViewport: null,
  });

  try {
    var page = await browser.newPage();
    await page.goto("https://accounts.google.com/ServiceLogin?service=mail", {
      waitUntil: "networkidle2", timeout: 30000,
    });
    console.log("[SETUP] Browser opened. Waiting for you to log in and close the browser...");
    await new Promise(function (resolve) { browser.on("disconnected", resolve); });
    console.log("");
    console.log("[SETUP] Browser closed. Login session saved!");
    console.log("[SETUP] Now run: node gmail-cli.js --open");
  } catch (err) {
    if (err.message && err.message.includes("disconnected")) {
      console.log("\n[SETUP] Browser closed. Login session saved!");
    } else { throw err; }
  }
}

function httpGetRaw(fullUrl) {
  return new Promise(function (resolve, reject) {
    http.get(fullUrl, function (res) {
      if (res.statusCode === 200) resolve(true);
      else resolve(false);
    }).on("error", function () { resolve(false); });
  });
}

// =============================================
// OPEN: Kill stale processes + start gmail_server.js
// =============================================
async function openServer() {
  // Always kill stale server + Chrome on debug port first
  var running = await checkServerRunning();
  if (running) {
    console.log("[OPEN] Killing stale server on port " + SERVER_PORT + "...");
    try { await httpPost("/close", {}); } catch (e) { /* expected */ }
    await new Promise(function (r) { setTimeout(r, 2000); });
  }

  // Kill any Chrome on debug port 9222 (zombie from --setup or previous session)
  if (process.platform === "win32") {
    try {
      require("child_process").execSync(
        'for /f "tokens=5" %a in (\'netstat -aon ^| findstr :' + DEBUG_PORT + ' ^| findstr LISTENING\') do taskkill /F /T /PID %a',
        { shell: "cmd.exe", stdio: "ignore" }
      );
      console.log("[OPEN] Killed stale Chrome on port " + DEBUG_PORT);
    } catch (e) { /* no stale process, OK */ }
  }
  await new Promise(function (r) { setTimeout(r, 1000); });

  // Check profile exists
  var localProfileDir = getLocalProfileDir();
  if (!fs.existsSync(path.join(localProfileDir, "Default"))) {
    console.error("ERROR: Gmail profile not found. Run --setup first:");
    console.error("  node gmail-cli.js --setup");
    process.exit(1);
  }

  // Start server as a foreground child (Claude Code sees it as background task)
  console.log("[OPEN] Starting gmail_server.js ...");
  var serverScript = path.join(__dirname, "gmail_server.js");
  var serverProc = spawn("node", [serverScript], {
    stdio: "inherit",
  });

  serverProc.on("exit", function (code) {
    console.log("[OPEN] Server exited with code " + code);
    process.exit(code || 0);
  });

  // Wait up to 30s for server to respond on /health
  try {
    await waitForServer(30000);
    var res = await httpGet("/health");
    console.log("[OPEN] Server ready on http://localhost:" + SERVER_PORT);
    console.log(JSON.stringify(res.data, null, 2));
  } catch (e) {
    console.error("[OPEN] Server did not respond within 30s. Check Chrome/Gmail login.");
    process.exit(1);
  }
}

// =============================================
// CLOSE: Shutdown server + Chrome
// =============================================
async function closeServer() {
  var running = await checkServerRunning();
  if (!running) {
    console.log("[CLOSE] Server is not running.");
    return;
  }

  console.log("[CLOSE] Sending shutdown command...");
  try {
    var res = await httpPost("/close", {});
    console.log(JSON.stringify(res.data, null, 2));
  } catch (err) {
    // Connection reset is expected after /close
    console.log("[CLOSE] Server shutdown complete.");
  }
}

// =============================================
// TEST: Health check via server
// =============================================
async function testConnection() {
  try {
    var res = await httpGet("/health");
    console.log("\n--- TEST RESULT ---");
    console.log("[SERVER]  " + (res.status === 200 ? "PASS - Running" : "FAIL"));
    console.log("[CHROME]  " + (res.data.chrome ? "PASS - Connected" : "FAIL - Not connected"));
    console.log("[URL]     " + (res.data.url || "N/A"));
    console.log("[RESULT]  " + (res.data.chrome ? "SUCCESS: Ready for demo!" : "FAIL: Run --open first"));
  } catch (err) {
    console.log("\n--- TEST RESULT ---");
    console.log("[SERVER]  FAIL - Not running");
    console.log("[RESULT]  Run --open first: node gmail-cli.js --open");
  }
}

// =============================================
// LIST: Get inbox mail list from server
// =============================================
async function listMails() {
  try {
    var res = await httpGet("/list");
    console.log(JSON.stringify(res.data, null, 2));
  } catch (err) {
    console.error("ERROR: Server not running. Run --open first.");
    process.exit(1);
  }
}

// =============================================
// READ: Read specific mail detail from server
// =============================================
async function readMail() {
  var args = parseArgs(process.argv.slice(2));
  try {
    var res = await httpGet("/read?index=" + args.index);
    console.log(JSON.stringify(res.data, null, 2));
  } catch (err) {
    console.error("ERROR: Server not running. Run --open first.");
    process.exit(1);
  }
}

// =============================================
// SEND: Send email via server
// =============================================
async function sendEmail() {
  var args = parseArgs(process.argv.slice(2));

  if (!args.to || !args.subject || !args.body) {
    console.error("Usage: node gmail-cli.js --send --to <email> --subject <subject> --body <body> [--cc <email>]");
    process.exit(1);
  }

  try {
    var payload = { to: args.to, subject: args.subject, body: args.body };
    if (args.cc) payload.cc = args.cc;
    if (args.attachments.length > 0) payload.attachments = args.attachments;
    var res = await httpPost("/send", payload);
    console.log(JSON.stringify(res.data, null, 2));
  } catch (err) {
    console.error("ERROR: Server not running. Run --open first.");
    process.exit(1);
  }
}

// =============================================
// MAIN
// =============================================
async function main() {
  var argv = process.argv;
  if (argv.includes("--setup")) return setup();
  if (argv.includes("--open")) return openServer();
  if (argv.includes("--close")) return closeServer();
  if (argv.includes("--test")) return testConnection();
  if (argv.includes("--list")) return listMails();
  if (argv.includes("--read")) return readMail();
  if (argv.includes("--send")) return sendEmail();

  // Default: show usage
  console.log("Gmail CLI - Server-based Gmail automation");
  console.log("");
  console.log("Setup:");
  console.log("  --setup              First-time Gmail login (opens Chrome)");
  console.log("");
  console.log("Server control:");
  console.log("  --open               Start server + Chrome + Gmail (background)");
  console.log("  --close              Shutdown server + Chrome");
  console.log("  --test               Check server status");
  console.log("");
  console.log("Commands (server must be running):");
  console.log("  --list               List inbox emails (JSON)");
  console.log("  --read --index <N>   Read email at index N (JSON)");
  console.log("  --send --to <email> --subject <text> --body <text> [--cc <email>] [--attach <file>]");
  console.log("");
  console.log("Workflow:");
  console.log("  1. node gmail-cli.js --setup     (first time only)");
  console.log("  2. node gmail-cli.js --open       (start server)");
  console.log("  3. node gmail-cli.js --list       (use commands)");
  console.log("  4. node gmail-cli.js --send ...   (send email)");
  console.log("  5. node gmail-cli.js --close      (done)");
  process.exit(0);
}

main().catch(function (err) {
  console.error("Failed:", err.message);
  process.exit(1);
});
