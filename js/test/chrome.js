import { spawn } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { extname, join } from "node:path";

const MEDIA_TYPES = {
  ".html": "text/html",
  ".js": "text/javascript",
  ".mjs": "text/javascript",
  ".wasm": "application/wasm",
  ".json": "application/json",
};

/** Undefined when Chrome is not installed. */
export const chrome = process.env.CHROME_PATH || [
  "/usr/bin/google-chrome",
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "C:/Program Files/Google/Chrome/Application/chrome.exe",
].find((path) => existsSync(path));

/** Opens a page in a headless Chrome with a new profile, and returns the function that closes it. */
export function openChrome(url, onError) {
  const profile = mkdtempSync(join(tmpdir(), "excelreader-chrome-"));
  const browser = spawn(
    chrome,
    ["--headless=new", "--no-first-run", "--use-mock-keychain", `--user-data-dir=${profile}`, url],
    { stdio: "ignore" },
  );
  const exited = new Promise((resolve) => browser.once("exit", resolve).once("error", resolve));
  browser.once("error", onError);
  return async () => {
    browser.kill();
    await exited;
    rmSync(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  };
}

/** Serves a file under `directory` and returns its path, or answers 404 and returns nothing. */
export function sendFile(response, directory, url) {
  const path = join(directory, decodeURIComponent(url.endsWith("/") ? `${url}index.html` : url));
  if (!path.startsWith(directory) || !existsSync(path)) {
    response.writeHead(404).end();
    return undefined;
  }
  response.writeHead(200, { "content-type": MEDIA_TYPES[extname(path)] ?? "application/octet-stream" });
  response.end(readFileSync(path));
  return path;
}
