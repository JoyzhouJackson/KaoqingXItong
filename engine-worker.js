const BASE_URL = new URL("./", self.location.href);
const RUNTIME_URL = new URL("runtime/pyodide-0.28.3/", BASE_URL);
const SOURCE_FILES = ["rules.py", "workbooks.py", "storage.py", "web_store.py"];
const CONTENT_TYPES = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  zip: "application/zip",
  txt: "text/plain;charset=utf-8",
  eml: "message/rfc822",
};

let engine;
let releaseSessionLock;
let queue = Promise.resolve();
let lastDatabaseSync = 0;

class WorkerFailure extends Error {
  constructor(message, status, fatal = false) {
    super(message);
    this.status = status;
    this.fatal = fatal;
  }
}

function reserveDataSession() {
  if (!self.navigator.locks || !self.indexedDB) {
    throw new WorkerFailure("当前浏览器无法安全保存审核数据。请在新版 Edge 或 Chrome 的普通窗口打开。", 503, true);
  }
  return new Promise((resolve, reject) => {
    self.navigator.locks.request(`attendance-review:${BASE_URL.pathname}`, { ifAvailable: true }, (lock) => {
      if (!lock) {
        reject(new WorkerFailure("考勤审核已在另一标签页打开。请关闭原标签页后刷新本页。", 409, true));
        return;
      }
      return new Promise((release) => {
        releaseSessionLock = release;
        resolve();
      });
    }).catch(reject);
  });
}

function syncFilesystem(pyodide, populate) {
  return new Promise((resolve, reject) => {
    pyodide.FS.syncfs(populate, (error) => {
      if (error) reject(error);
      else resolve();
    });
  });
}

const PYTHON_BRIDGE = `
import json as _json
import sys as _sys

_sys.path.insert(0, "/engine")
from web_store import WebStore as _WebStore
_attendance_store = _WebStore("/persist")

def _browser_request(message):
    request = _json.loads(message)
    try:
        result = _attendance_store.dispatch(request["route"], request["params"], request["body"])
    except FileNotFoundError as error:
        return ("error", 404, str(error) or "未找到请求的本地记录。")
    except ValueError as error:
        return ("error", 400, str(error))
    if isinstance(result, tuple) and len(result) >= 2 and isinstance(result[1], bytes):
        mime = result[2] if len(result) == 3 else ""
        return ("binary", result[0], result[1], mime)
    return ("json", _json.dumps(result, ensure_ascii=False, default=str))

_browser_request
`;

async function openEngine() {
  try {
    await reserveDataSession();
    importScripts(new URL("pyodide.js", RUNTIME_URL).href);
    const pyodide = await self.loadPyodide({ indexURL: RUNTIME_URL.href });
    await pyodide.loadPackage([
      "sqlite3",
      new URL("et_xmlfile-2.0.0-py3-none-any.whl", RUNTIME_URL).href,
      new URL("openpyxl-3.1.5-py2.py3-none-any.whl", RUNTIME_URL).href,
    ]);
    pyodide.FS.mkdir("/engine");
    await Promise.all(SOURCE_FILES.map(async (name) => {
      const response = await fetch(new URL(`engine/${name}`, BASE_URL), { redirect: "error" });
      if (!response.ok) throw new Error("缺少本地审核程序文件。");
      pyodide.FS.writeFile(`/engine/${name}`, await response.text());
    }));

    const namespace = await self.crypto.subtle.digest("SHA-256", new TextEncoder().encode(BASE_URL.pathname));
    const identifier = Array.from(new Uint8Array(namespace), (part) => part.toString(16).padStart(2, "0")).join("");
    const mountPath = `/attendance-${identifier}`;
    pyodide.FS.mkdir(mountPath);
    pyodide.FS.mount(pyodide.FS.filesystems.IDBFS, {}, mountPath);
    pyodide.FS.symlink(mountPath, "/persist");
    try {
      await syncFilesystem(pyodide, true);
    } catch {
      throw new WorkerFailure("无法读取浏览器本地存储。请检查站点数据是否被浏览器限制，再刷新重试。", 503, true);
    }
    const databasePath = `${mountPath}/attendance.sqlite3`;
    if (pyodide.FS.readdir(mountPath).includes("attendance.sqlite3")) {
      lastDatabaseSync = pyodide.FS.stat(databasePath).mtime.getTime();
    }
    const dispatch = pyodide.runPython(PYTHON_BRIDGE);
    return { dispatch, pyodide, databasePath };
  } catch (error) {
    if (error instanceof WorkerFailure) throw error;
    throw new WorkerFailure("本地审核引擎未能加载完整。请确认网站资源可访问后刷新重试。", 503, true);
  }
}

async function commitLocalDatabase(pyodide, databasePath) {
  try {
    const stamp = Math.max(Date.now(), lastDatabaseSync + 1, pyodide.FS.stat(databasePath).mtime.getTime() + 1);
    pyodide.FS.utime(databasePath, stamp, stamp);
    await syncFilesystem(pyodide, false);
    lastDatabaseSync = stamp;
  } catch {
    throw new WorkerFailure("本次操作未能保存到浏览器。请检查本站存储空间，刷新后查看已保存的结果。", 507, true);
  }
}

async function handle({ id, route, method, params, body }) {
  try {
    engine ??= openEngine();
    const { dispatch, pyodide, databasePath } = await engine;
    const receipt = dispatch(JSON.stringify({ route, method, params, body: body ?? null }));
    let reply;
    try {
      reply = receipt.toJs({ create_proxies: false });
    } finally {
      receipt.destroy();
    }
    const [kind, first, second, mime] = reply;
    if (kind === "error") throw new WorkerFailure(second, first);

    if ((method !== "GET" && method !== "HEAD") || body != null) await commitLocalDatabase(pyodide, databasePath);
    if (kind === "binary") {
      const bytes = new Uint8Array(second);
      const extension = first.split(".").at(-1)?.toLowerCase();
      const contentType = mime || CONTENT_TYPES[extension] || "application/octet-stream";
      self.postMessage({ id, binary: { name: first, bytes, contentType } }, [bytes.buffer]);
    } else {
      self.postMessage({ id, result: JSON.parse(first) });
    }
  } catch (error) {
    const { status, message, fatal } = error instanceof WorkerFailure
      ? error
      : new WorkerFailure("本地审核未完成。请刷新后重试，或核对导入的数据表。", 500);
    self.postMessage({ id, error: { status, message }, fatal });
    if (fatal) {
      releaseSessionLock?.();
      self.close();
    }
  }
}

self.addEventListener("message", ({ data }) => {
  queue = queue.then(() => handle(data));
});
