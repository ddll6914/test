/**
 * Gmail Server - HTTP server that owns Chrome browser + Gmail page
 * AutoSurf pattern: server holds browser, clients send HTTP commands
 *
 * Endpoints:
 *   GET  /health        - Server + Chrome status
 *   GET  /list          - Inbox mail list (JSON)
 *   GET  /read?index=N  - Read mail detail at index N (JSON)
 *   POST /send          - Send email (to, subject, body, cc)
 *   POST /close         - Shutdown Chrome + server
 */

const puppeteer = require("puppeteer-core");
const http = require("http");
const path = require("path");
const os = require("os");
const fs = require("fs");
const { spawn } = require("child_process");
const url = require("url");

var PORT = 3101;
var GMAIL_INBOX_URL = "https://mail.google.com/mail/u/0/#inbox";

// --- State ---
var browser = null;
var page = null;

// --- Gmail DOM Selectors ---
var S = {
  row: "tr.zA",
  rowUnread: "tr.zA.zE",
  rowSender: "span.yP[email]",
  rowSubject: "td.a4W .y6 span.bog",
  rowSnippet: "td.a4W span.y2",
  rowTime: "td.xW span[title]",
  detailSubject: "h2[data-thread-perm-id]",
  detailSender: "span[email].gD",
  detailDate: "span.g3",
  detailBody: "div.a3s.aiL",
  composeBtn: 'div[gh="cm"]',
  composeDialog: 'div[role="dialog"]',
  composeTo: 'input[role="combobox"]',
  composeSubject: 'input[name="subjectbox"]',
  composeBody: 'div[role="textbox"][contenteditable="true"]',
};

// --- Chrome path detection ---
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

// --- Wait for debug port ---
function waitForDebugPort(port, timeout) {
  timeout = timeout || 20000;
  var start = Date.now();
  return new Promise(function (resolve, reject) {
    function attempt() {
      if (Date.now() - start > timeout) {
        return reject(new Error("Chrome debugging port timeout (" + timeout + "ms)"));
      }
      var req = http.get("http://localhost:" + port + "/json/version", function (res) {
        if (res.statusCode === 200) resolve(true);
        else setTimeout(attempt, 500);
      });
      req.on("error", function () { setTimeout(attempt, 500); });
      req.setTimeout(2000, function () { req.destroy(); setTimeout(attempt, 500); });
    }
    attempt();
  });
}

// --- Launch Chrome via puppeteer.launch + open Gmail ---
async function initBrowser() {
  var chromePath = findChromePath();
  if (!chromePath) throw new Error("Chrome not found");

  var localProfileDir = getLocalProfileDir();
  if (!fs.existsSync(path.join(localProfileDir, "Default"))) {
    throw new Error("Gmail profile not found. Run --setup first.");
  }

  console.log("[SERVER] Launching Chrome via puppeteer.launch...");

  browser = await puppeteer.launch({
    executablePath: chromePath,
    headless: false,
    userDataDir: localProfileDir,
    ignoreDefaultArgs: ["--enable-automation"],
    args: [
      "--no-first-run",
      "--no-default-browser-check",
      "--disable-infobars",
      "--window-size=1200,900",
    ],
    defaultViewport: null,
  });

  console.log("[SERVER] Chrome launched.");

  // Use first tab and navigate to Gmail
  // Gmail keeps persistent connections so use domcontentloaded + manual wait
  var pages = await browser.pages();
  page = pages.length > 0 ? pages[0] : await browser.newPage();
  await page.goto(GMAIL_INBOX_URL, { waitUntil: "domcontentloaded", timeout: 30000 });
  await page.bringToFront();
  await new Promise(function (r) { setTimeout(r, 5000); });

  // Close extra tabs if any (keep only the Gmail tab)
  pages = await browser.pages();
  for (var pi = 0; pi < pages.length; pi++) {
    if (pages[pi] !== page) {
      try { await pages[pi].close(); } catch (e) { /* ignore */ }
    }
  }

  // Extract logged-in email address for verification
  var loggedEmail = await page.evaluate(function () {
    var profileBtn = document.querySelector('a[aria-label*="Google"]');
    if (profileBtn) {
      var ariaLabel = profileBtn.getAttribute('aria-label');
      var match = ariaLabel.match(/[\w.-]+@[\w.-]+\.\w+/);
      if (match) return match[0];
    }
    var gbElement = document.querySelector('div[data-email]');
    if (gbElement) return gbElement.getAttribute('data-email');
    var emailSpan = document.querySelector('span[email]');
    if (emailSpan) return emailSpan.getAttribute('email');
    return null;
  });

  if (loggedEmail) {
    console.log("[SERVER] Gmail inbox loaded.");
    console.log("[SERVER] LOGGED_IN: " + loggedEmail);
  } else {
    console.log("[SERVER] Gmail inbox loaded (email detection failed).");
  }
}

// --- Ensure page is valid (auto-reconnect on detached frame) ---
async function ensurePageValid() {
  try {
    if (!page) throw new Error("page is null");
    // Simple check: try to evaluate something on the page
    await page.evaluate(function () { return document.title; });
    return true;
  } catch (e) {
    console.log("[SERVER] Page detached or invalid: " + e.message);
    console.log("[SERVER] Attempting auto-reconnect...");
    try {
      browser = await puppeteer.connect({
        browserURL: "http://localhost:" + DEBUG_PORT,
        defaultViewport: null,
      });
      var pages = await browser.pages();
      // Find Gmail tab or use first available
      page = null;
      for (var i = 0; i < pages.length; i++) {
        var pageUrl = pages[i].url();
        if (pageUrl.includes("mail.google.com")) {
          page = pages[i];
          break;
        }
      }
      if (!page && pages.length > 0) {
        page = pages[0];
        await page.goto(GMAIL_INBOX_URL, { waitUntil: "domcontentloaded", timeout: 30000 });
        await new Promise(function (r) { setTimeout(r, 2000); });
      }
      if (!page) throw new Error("No pages found after reconnect");
      console.log("[SERVER] Auto-reconnect successful.");
      return true;
    } catch (reconnectErr) {
      console.log("[SERVER] Auto-reconnect failed: " + reconnectErr.message);
      throw new Error("Page detached and reconnect failed. Please restart server.");
    }
  }
}

// --- Navigate back to inbox ---
async function goToInbox() {
  await ensurePageValid();
  var currentUrl = page.url();
  if (!currentUrl.includes("#inbox")) {
    await page.goto(GMAIL_INBOX_URL, { waitUntil: "domcontentloaded", timeout: 15000 });
    await new Promise(function (r) { setTimeout(r, 1500); });
  }
}

// --- Cleanup ---
async function shutdownBrowser() {
  // puppeteer.launch manages Chrome process - browser.close() kills it
  try { if (browser) await browser.close(); } catch (e) { /* ignore */ }
  browser = null;
  page = null;
}

// =============================================
// Route handlers
// =============================================

async function handleHealth(req, res) {
  var status = {
    server: "gmail-server",
    port: PORT,
    chrome: !!browser,
    page: !!page,
    url: page ? page.url() : null,
  };
  sendJson(res, 200, status);
}

async function handleList(req, res) {
  try {
    await goToInbox();
    var mails = await page.evaluate(function () {
      var rows = document.querySelectorAll("tr.zA");
      var result = [];
      for (var i = 0; i < rows.length; i++) {
        var tr = rows[i];
        var senderEl = tr.querySelector("span.yP[email]");
        var subjectEl = tr.querySelector("td.a4W .y6 span.bog");
        var snippetEl = tr.querySelector("td.a4W span.y2");
        var timeEl = tr.querySelector("td.xW span[title]");
        var isUnread = tr.classList.contains("zE");
        result.push({
          index: i,
          sender: senderEl ? (senderEl.getAttribute("name") || senderEl.textContent.trim()) : "",
          senderEmail: senderEl ? senderEl.getAttribute("email") : "",
          subject: subjectEl ? subjectEl.textContent.trim() : "",
          snippet: snippetEl ? snippetEl.textContent.trim().replace(/^ - /, "") : "",
          time: timeEl ? (timeEl.getAttribute("title") || timeEl.textContent.trim()) : "",
          unread: isUnread,
        });
      }
      return result;
    });
    sendJson(res, 200, { status: "ok", count: mails.length, mails: mails });
  } catch (err) {
    sendJson(res, 500, { status: "error", message: err.message });
  }
}

async function handleRead(req, res) {
  try {
    var parsed = url.parse(req.url, true);
    var targetIndex = parseInt(parsed.query.index, 10) || 0;

    await goToInbox();

    // Click the target mail row
    var clicked = await page.evaluate(function (idx) {
      var rows = document.querySelectorAll("tr.zA");
      if (idx < rows.length) { rows[idx].click(); return true; }
      return false;
    }, targetIndex);

    if (!clicked) {
      sendJson(res, 404, { status: "error", message: "Mail at index " + targetIndex + " not found." });
      return;
    }

    await new Promise(function (r) { setTimeout(r, 3000); });

    var detail = await page.evaluate(function () {
      var subjectEl = document.querySelector("h2[data-thread-perm-id]");
      var senderEl = document.querySelector("span[email].gD");
      var dateEl = document.querySelector("span.g3");
      var bodyEl = document.querySelector("div.a3s.aiL") || document.querySelector("div.a3s");

      var attachments = [];
      document.querySelectorAll("div.aQH span.aV3, span.aZo, span.aQw").forEach(function (el) {
        attachments.push(el.textContent.trim());
      });

      return {
        subject: subjectEl ? subjectEl.textContent.trim() : "",
        sender: senderEl ? (senderEl.getAttribute("name") || senderEl.textContent.trim()) : "",
        senderEmail: senderEl ? senderEl.getAttribute("email") : "",
        date: dateEl ? (dateEl.getAttribute("title") || dateEl.textContent.trim()) : "",
        body: bodyEl ? bodyEl.innerText.trim() : "",
        bodyHtml: bodyEl ? bodyEl.innerHTML : "",
        attachments: attachments,
      };
    });

    // Return to inbox for next command
    await goToInbox();

    sendJson(res, 200, { status: "ok", mail: detail });
  } catch (err) {
    // Try to go back to inbox even on error
    try { await goToInbox(); } catch (e) { /* ignore */ }
    sendJson(res, 500, { status: "error", message: err.message });
  }
}

async function handleSend(req, res) {
  try {
    var body = await readBody(req);
    var args = JSON.parse(body);

    if (!args.to || !args.subject || !args.body) {
      sendJson(res, 400, { status: "error", message: "Required: to, subject, body" });
      return;
    }

    await goToInbox();

    // Click compose button
    await page.waitForSelector('div[gh="cm"]', { timeout: 10000 });
    await page.click('div[gh="cm"]');

    // Wait for compose dialog
    await page.waitForSelector('div[role="dialog"]', { timeout: 10000 });
    await new Promise(function (r) { setTimeout(r, 1000); });

    // Fill To field
    var toInput = await page.$('input[role="combobox"]');
    if (toInput) {
      await toInput.click();
      await toInput.type(args.to, { delay: 30 });
      await page.keyboard.press("Tab");
    }

    // Fill Subject
    var subjectInput = await page.$('input[name="subjectbox"]');
    if (subjectInput) {
      await subjectInput.click();
      await subjectInput.type(args.subject, { delay: 20 });
    }

    // Fill Body
    var bodyField = await page.$('div[role="textbox"][contenteditable="true"]');
    if (bodyField) {
      await bodyField.click();
      var bodyLines = args.body.split("\\n");
      for (var i = 0; i < bodyLines.length; i++) {
        if (i > 0) await page.keyboard.press("Enter");
        await page.keyboard.type(bodyLines[i], { delay: 10 });
      }
    }

    // Fill CC if provided
    if (args.cc) {
      var ccLink = await page.evaluateHandle(function () {
        var links = document.querySelectorAll("span[role='link']");
        for (var i = 0; i < links.length; i++) {
          if (links[i].textContent.trim().indexOf("Cc") !== -1 || links[i].textContent.trim().indexOf("cc") !== -1) {
            return links[i];
          }
        }
        return null;
      });
      if (ccLink && await ccLink.asElement()) {
        await ccLink.asElement().click();
        await new Promise(function (r) { setTimeout(r, 500); });
        var ccInput = await page.$('input[aria-label*="Cc"]');
        if (ccInput) {
          await ccInput.type(args.cc, { delay: 30 });
          await page.keyboard.press("Tab");
        }
      }
    }

    await new Promise(function (r) { setTimeout(r, 500); });

    // Upload attachments if provided
    var attachedFiles = [];
    if (args.attachments && args.attachments.length > 0) {
      // Find the hidden file input in the compose dialog
      var fileInput = await page.$('div[role="dialog"] input[type="file"]');
      if (!fileInput) {
        // Try broader search - Gmail may nest the input differently
        fileInput = await page.$('input[type="file"][name="Filedata"]');
      }
      if (!fileInput) {
        // Last resort: find any file input on the page
        var inputs = await page.$$('input[type="file"]');
        if (inputs.length > 0) fileInput = inputs[inputs.length - 1];
      }

      if (fileInput) {
        for (var fi = 0; fi < args.attachments.length; fi++) {
          var filePath = args.attachments[fi];
          // Resolve to absolute path
          if (!path.isAbsolute(filePath)) {
            filePath = path.resolve(filePath);
          }
          if (fs.existsSync(filePath)) {
            await fileInput.uploadFile(filePath);
            attachedFiles.push(path.basename(filePath));
            console.log("[SEND] Attached: " + path.basename(filePath));
            // Wait for upload to complete
            await new Promise(function (r) { setTimeout(r, 2000); });
          } else {
            console.log("[SEND] File not found: " + filePath);
          }
        }
        // Extra wait for large files to finish uploading
        await new Promise(function (r) { setTimeout(r, 2000); });
      } else {
        console.log("[SEND] WARNING: File input not found in compose dialog");
      }
    }

    // Send via Ctrl+Enter
    await page.keyboard.down("Control");
    await page.keyboard.press("Enter");
    await page.keyboard.up("Control");

    await new Promise(function (r) { setTimeout(r, 3000); });

    sendJson(res, 200, {
      status: "sent",
      to: args.to,
      subject: args.subject,
      cc: args.cc || undefined,
      attachments: attachedFiles.length > 0 ? attachedFiles : undefined,
    });
  } catch (err) {
    sendJson(res, 500, { status: "error", message: err.message });
  }
}

async function handleClose(req, res) {
  sendJson(res, 200, { status: "ok", message: "Shutting down..." });
  await shutdownBrowser();
  console.log("[SERVER] Shutdown complete.");
  process.exit(0);
}

// =============================================
// HTTP utilities
// =============================================

function sendJson(res, statusCode, data) {
  var body = JSON.stringify(data, null, 2);
  res.writeHead(statusCode, {
    "Content-Type": "application/json; charset=utf-8",
    "Content-Length": Buffer.byteLength(body),
  });
  res.end(body);
}

function readBody(req) {
  return new Promise(function (resolve, reject) {
    var chunks = [];
    req.on("data", function (chunk) { chunks.push(chunk); });
    req.on("end", function () { resolve(Buffer.concat(chunks).toString()); });
    req.on("error", reject);
  });
}

// =============================================
// HTTP Server + Router
// =============================================

var server = http.createServer(function (req, res) {
  var parsed = url.parse(req.url, true);
  var pathname = parsed.pathname;
  var method = req.method.toUpperCase();

  console.log("[" + method + "] " + pathname);

  // Route
  if (method === "GET" && pathname === "/health") {
    handleHealth(req, res).catch(function (e) { sendJson(res, 500, { error: e.message }); });
  } else if (method === "GET" && pathname === "/list") {
    handleList(req, res).catch(function (e) { sendJson(res, 500, { error: e.message }); });
  } else if (method === "GET" && pathname === "/read") {
    handleRead(req, res).catch(function (e) { sendJson(res, 500, { error: e.message }); });
  } else if (method === "POST" && pathname === "/send") {
    handleSend(req, res).catch(function (e) { sendJson(res, 500, { error: e.message }); });
  } else if (method === "POST" && pathname === "/close") {
    handleClose(req, res).catch(function (e) { sendJson(res, 500, { error: e.message }); });
  } else if (method === "POST" && pathname === "/debug") {
    (async function () {
      try {
        var body = await readBody(req);
        var args = JSON.parse(body);
        var result = await page.evaluate(new Function("return (" + args.code + ")()"));
        sendJson(res, 200, { result: result });
      } catch (e) { sendJson(res, 500, { error: e.message }); }
    })();
  } else {
    sendJson(res, 404, { error: "Not found: " + pathname });
  }
});

// =============================================
// Startup
// =============================================

async function main() {
  try {
    await initBrowser();

    server.listen(PORT, function () {
      console.log("[SERVER] Gmail server ready on http://localhost:" + PORT);
      console.log("[SERVER] Endpoints: /health /list /read?index=N /send /close");
    });
  } catch (err) {
    console.error("[SERVER] Startup failed: " + err.message);
    await shutdownBrowser();
    process.exit(1);
  }
}

// Graceful shutdown on signals
process.on("SIGINT", async function () {
  console.log("\n[SERVER] SIGINT received, shutting down...");
  await shutdownBrowser();
  process.exit(0);
});

process.on("SIGTERM", async function () {
  console.log("\n[SERVER] SIGTERM received, shutting down...");
  await shutdownBrowser();
  process.exit(0);
});

main();
