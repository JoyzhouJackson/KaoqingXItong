const WORKER_URL = new URL("./engine-worker.js", import.meta.url);
const pending = new Map();
let activeWorker;
let nextId = 0;

function requestError(message, status = 500) {
  const error = new Error(message);
  error.status = status;
  return error;
}

function stopWorker(source, error) {
  if (activeWorker !== source) return;
  activeWorker = undefined;
  source.terminate();
  for (const task of pending.values()) task.reject(error);
  pending.clear();
}

function startWorker() {
  if (activeWorker) return activeWorker;
  if (!globalThis.Worker) throw requestError("当前浏览器无法启动本地审核，请使用新版 Edge 或 Chrome。", 503);

  const source = new Worker(WORKER_URL, { name: "考勤本地审核" });
  activeWorker = source;
  source.addEventListener("message", ({ data }) => {
    if (activeWorker !== source) return;
    const task = pending.get(data.id);
    if (!task) return;
    pending.delete(data.id);
    if (data.error) {
      const error = requestError(data.error.message, data.error.status);
      task.reject(error);
      if (data.fatal) stopWorker(source, error);
    } else if (data.binary) {
      const { name, bytes, contentType } = data.binary;
      task.resolve({ name, blob: new Blob([bytes], { type: contentType }) });
    } else {
      task.resolve(data.result);
    }
  });
  source.addEventListener("error", () => {
    stopWorker(source, requestError("本地审核引擎无法启动，请刷新页面后再试。", 503));
  });
  source.addEventListener("messageerror", () => {
    stopWorker(source, requestError("浏览器无法读取本地审核结果，请刷新后再试。", 503));
  });
  return source;
}

export async function request(route, { method = "GET", params = {}, body } = {}) {
  const source = startWorker();
  const id = ++nextId;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    try {
      source.postMessage({ id, route, method: method.toUpperCase(), params, body });
    } catch {
      pending.delete(id);
      reject(requestError("浏览器无法读取本次请求，请重新选择文件后再试。", 400));
    }
  });
}

globalThis.addEventListener("pagehide", () => {
  if (activeWorker) stopWorker(activeWorker, requestError("页面已关闭，本次操作已中止。", 503));
});
