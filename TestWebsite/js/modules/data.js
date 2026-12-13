// Networking, storage, WebAssembly and worker checks.
export async function jsonApi() {
  const r = await fetch("data/api/status.json", { cache: "no-store" });
  const j = await r.json();
  document.getElementById("apiOut").textContent = `${j.service}: ${j.status} (${j.items.length} items)`;
  return j.status === "ok" ? ["pass", "fetch() returned JSON"] : ["fail", "unexpected JSON"];
}

export function xhr() {
  return new Promise(res => {
    const x = new XMLHttpRequest();
    x.open("GET", "data/api/items.json");
    x.responseType = "json";
    x.onload = () => {
      const ok = x.status === 200 && Array.isArray(x.response);
      document.getElementById("xhrOut").textContent = ok ? `Loaded ${x.response.length} items` : "Failed";
      res(ok ? ["pass", "XHR JSON"] : ["fail", "status " + x.status]);
    };
    x.onerror = () => res(["fail", "network error"]);
    x.send();
  });
}

export async function wasm() {
  const bytes = await (await fetch("assets/wasm/add.wasm")).arrayBuffer();
  const { instance } = await WebAssembly.instantiate(bytes);
  const r = instance.exports.add(2, 3);
  document.getElementById("wasmOut").textContent = "add(2, 3) = " + r;
  return r === 5 ? ["pass", "WebAssembly add() = 5"] : ["fail", "got " + r];
}

export function worker() {
  return new Promise(res => {
    const w = new Worker("js/workers/primes.js");
    w.onmessage = e => {
      document.getElementById("workerOut").textContent = `Worker found ${e.data.count} primes below 50,000`;
      res(e.data.count === 5133 ? ["pass", "worker computed"] : ["fail", "wrong count " + e.data.count]);
      w.terminate();
    };
    w.onerror = e => res(["fail", e.message]);
    w.postMessage(50000);
  });
}

export async function storage() {
  const key = "liveweb-test";
  const prev = localStorage.getItem(key);
  const visits = (parseInt(prev || "0", 10) || 0) + 1;
  localStorage.setItem(key, String(visits));
  sessionStorage.setItem(key, "ok");
  document.getElementById("storageOut").textContent = `Page loads remembered: ${visits}`;
  return localStorage.getItem(key) === String(visits) && sessionStorage.getItem(key) === "ok" ? ["pass", "local + session storage"] : ["fail", "storage mismatch"];
}

export async function serviceWorker() {
  if (!("serviceWorker" in navigator)) {
    document.getElementById("swOut").textContent = "Not available in this context (normal for local file hosting).";
    return ["info", "not available"];
  }
  try {
    const reg = await navigator.serviceWorker.register("sw.js");
    document.getElementById("swOut").textContent = "Registered (scope " + new URL(reg.scope).pathname + ")";
    return ["pass", "registered"];
  } catch (e) {
    document.getElementById("swOut").textContent = "Not available here: " + e.message;
    return ["info", e.message];
  }
}
