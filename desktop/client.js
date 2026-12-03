const BASE_URL = new URL("./", import.meta.url);

function failure(message, status) {
  const error = new Error(message);
  error.status = status;
  return error;
}

function attachmentName(disposition) {
  const utf8 = disposition.match(/filename\*\s*=\s*UTF-8''([^;]+)/i)?.[1];
  if (utf8) {
    try {
      return decodeURIComponent(utf8.trim().replace(/^"|"$/g, ""));
    } catch {
      return "考勤文件";
    }
  }
  return disposition.match(/filename\s*=\s*"([^"]+)"/i)?.[1]
    || disposition.match(/filename\s*=\s*([^;]+)/i)?.[1]?.trim()
    || "考勤文件";
}

export async function request(route, { method = "GET", params = {}, body } = {}) {
  if (BASE_URL.hostname !== "127.0.0.1" || BASE_URL.protocol !== "http:" || BASE_URL.origin !== location.origin) {
    throw failure("请先双击考勤审核助手，在它打开的本机页面中使用。", 503);
  }
  const name = String(route).replace(/^\/+/, "").replace(/^api\//, "");
  if (!/^[a-z][a-z0-9-]*$/i.test(name)) throw failure("找不到该操作。", 404);

  const url = new URL(`api/${name}`, BASE_URL);
  for (const [key, value] of Object.entries(params)) {
    if (value !== undefined && value !== null) url.searchParams.append(key, String(value));
  }

  const verb = method.toUpperCase();
  const options = { method: verb, mode: "same-origin", redirect: "error", cache: "no-store", headers: {} };
  if (verb !== "GET" && verb !== "HEAD") {
    options.headers["X-Requested-With"] = "AttendanceLocal";
    options.headers["Content-Type"] = "application/json";
    options.body = JSON.stringify(body ?? {});
  }

  let response;
  try {
    response = await fetch(url, options);
  } catch {
    throw failure("本机考勤审核助手未连接，请重新打开程序后再试。", 503);
  }
  if (!response.ok) {
    const data = await response.json().catch(() => null);
    const message = [data?.error, data?.message].find((value) => typeof value === "string" && value.trim());
    throw failure(message || "本次操作未完成，请核对操作后再试。", response.status);
  }

  const disposition = response.headers.get("Content-Disposition");
  if (disposition) return { name: attachmentName(disposition), blob: await response.blob() };
  return response.json();
}
