import { spawn, spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync } from "node:fs";
import { rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { extname, join } from "node:path";

const MEDIA_TYPES = {
  ".html": "text/html",
  ".js": "text/javascript",
  ".mjs": "text/javascript",
  ".wasm": "application/wasm",
  ".json": "application/json",
};

const CANDIDATES = [
  {
    name: "Chrome",
    paths: [
      process.env.CHROME_PATH,
      "/usr/bin/google-chrome",
      "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
      "C:/Program Files/Google/Chrome/Application/chrome.exe",
    ],
    toArguments: (profile) => ["--headless=new", "--no-first-run", "--use-mock-keychain", `--user-data-dir=${profile}`],
  },
  {
    name: "Firefox",
    paths: [
      process.env.FIREFOX_PATH,
      "/usr/bin/firefox",
      "/Applications/Firefox.app/Contents/MacOS/firefox",
      "C:/Program Files/Mozilla Firefox/firefox.exe",
    ],
    // On Windows firefox.exe starts the browser and exits, unless it is told to wait.
    toArguments: (profile) => ["--headless", "--no-remote", "--wait-for-browser", "--profile", profile],
  },
];

/** The installed browsers. One named by its environment variable counts as installed, so a wrong path fails. */
export const browsers = CANDIDATES.flatMap(({ name, paths: [named, ...usual], toArguments }) => {
  const path = named || usual.find((candidate) => existsSync(candidate));
  return path ? [{ name, path, toArguments }] : [];
});

/** Opens a page in a headless browser with a new profile, and returns the function that closes it. */
export function openBrowser({ name, path, toArguments }, url, onError) {
  const profile = mkdtempSync(join(tmpdir(), `excelreader-${name.toLowerCase()}-`));
  const browser = spawn(path, [...toArguments(profile), url], { stdio: "ignore" });
  const exited = new Promise((resolve) => browser.once("exit", resolve).once("error", resolve));
  browser.once("error", onError);
  return async () => {
    stop(browser);
    await exited;
    await rm(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  };
}

function stop(browser) {
  if (process.platform === "win32" && browser.pid) {
    // Ending the process that started Firefox would leave Firefox itself running.
    spawnSync("taskkill", ["/pid", String(browser.pid), "/t", "/f"], { stdio: "ignore" });
    return;
  }
  browser.kill();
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
