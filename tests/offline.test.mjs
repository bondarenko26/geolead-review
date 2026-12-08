import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import vm from "node:vm";

test("офлайн-кэш содержит интерфейс, обработчик Excel и файлы установки", async () => {
  const dir = new URL("../dist/", import.meta.url);
  const base = new URL("https://local.example/app/");
  const listeners = new Map();
  const assets = new Map();
  const cache = {
    async addAll(requests) {
      for (const request of requests) {
        assert.equal(new URL(request.url).origin, base.origin);
        const name = request.url.slice(base.href.length) || "index.html";
        assets.set(request.url, new Response(readFileSync(new URL(name, dir))));
      }
    },
    async match(key) {
      return assets.get(key)?.clone();
    },
  };
  const self = {
    location: { href: new URL("sw.js", base).href },
    addEventListener: (name, callback) => listeners.set(name, callback),
    skipWaiting: async () => {},
    clients: { claim: async () => {} },
  };
  vm.runInNewContext(readFileSync(new URL("sw.js", dir), "utf8"), {
    self, URL, Request, caches: { open: async () => cache, keys: async () => [] },
    fetch() { throw new Error("Сеть отключена"); },
  });
  let promise;
  const lifecycle = { waitUntil: result => { promise = result; } };
  listeners.get("install")(lifecycle);
  await promise;
  listeners.get("activate")(lifecycle);
  await promise;

  function load(url, mode = "same-origin") {
    let response;
    listeners.get("fetch")({
      request: { url, method: "GET", mode },
      respondWith: value => { response = value; },
    });
    return response;
  }
  const html = await (await load(base.href, "navigate")).text();
  assert.match(html, /Проверка выгрузок/);
  for (const file of ["app.mjs", "sheet-worker.mjs", "sheet.mjs", "vendor/xlsx.mjs", "manifest.webmanifest", "icons/review-180.png"]) {
    assert.ok(await load(new URL(file, base).href));
  }
  assert.equal(load("https://yandex.ru/maps/", "navigate"), undefined);
});
