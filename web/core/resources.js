(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowResources = api;
})(globalThis, function () {
  "use strict";
  const error = (code, message) => Object.assign(new Error(message), { code });
  async function* cancellableInput(input, signal) {
    const iterator = input[Symbol.asyncIterator]?.() || input[Symbol.iterator]();
    let ended = false;
    async function next() {
      signal.throwIfAborted();
      let interrupt;
      try {
        const cancelled = new Promise((_,reject) => {
          interrupt = () => reject(signal.reason);
          signal.addEventListener("abort",interrupt,{once:true});
        });
        return await Promise.race([Promise.resolve().then(() => iterator.next()),cancelled]);
      } finally { signal.removeEventListener("abort",interrupt); }
    }
    try {
      while (true) {
        const step = await next();
        if (step.done) { ended = true; return; }
        yield step.value;
      }
    } finally {
      if (!ended && iterator.return) Promise.resolve().then(() => iterator.return()).catch(() => {});
    }
  }
  function create(client, fetchBytes = fetch, lifetime) {
    const scope = new AbortController();
    const active = new Set();
    const signalFor = signal => AbortSignal.any([scope.signal, lifetime, signal].filter(Boolean));
    const request = (method, params, signal) => client.request(method, params, { signal });
    const close = async lease => {
      if (active.delete(lease)) await request("files.close", { lease }).catch(() => {});
    };
    async function open(method, params, signal) {
      signal.throwIfAborted();
      // Keep the receipt even when cancellation races native lease creation.
      const result = await request(method, params);
      active.add(result.lease);
      try {
        signal.throwIfAborted();
        if (!Number.isSafeInteger(result.size) || result.size < 0 || result.size > 134217728 ||
            !Number.isSafeInteger(result.chunkSize) || result.chunkSize < 1 || result.chunkSize > 262144 ||
            !/^\/\.rnow-data\/[0-9a-f-]+\/[0-9a-f-]+\/$/.test(result.url) || !result.url.endsWith("/" + result.lease + "/"))
          throw error("PROTOCOL_ERROR", "Некорректный дескриптор потока.");
        return result;
      } catch (e) { await close(result.lease); throw e; }
    }
    async function chunk(lease, offset, signal, bytes) {
      signal.throwIfAborted();
      const response = await fetchBytes(lease.url + offset, {
        method: bytes ? "PUT" : "GET", body: bytes, signal,
        redirect: "error", credentials: "omit", cache: "no-store"
      });
      if (!response.ok) throw error("STALE_CURSOR", "Поток закрыт или смещение устарело.");
      return response;
    }
    async function readStream(target, { signal: caller } = {}) {
      const signal = signalFor(caller);
      const lease = await open("files.openRead", target, signal);
      let used = false;
      const release = () => close(lease.lease);
      signal.addEventListener("abort", release, { once: true });
      const finish = async () => { signal.removeEventListener("abort", release); await release(); };
      return { size: lease.size, revision: lease.revision, close: finish,
        async *[Symbol.asyncIterator]() {
          if (used || !active.has(lease.lease)) throw error("CLOSED", "Поток закрыт.");
          used = true;
          try {
            for (let offset = 0; offset < lease.size;) {
              const response = await chunk(lease, offset, signal);
              const value = new Uint8Array(await response.arrayBuffer());
              signal.throwIfAborted();
              if (value.length !== Math.min(lease.size - offset, lease.chunkSize)) throw error("IO_ERROR", "Неполный блок.");
              offset += value.length;
              yield value;
            }
          } finally { await finish(); }
        }
      };
    }
    async function writeStream(target, input, size, expectedRevision, { signal: caller } = {}) {
      if (!Number.isSafeInteger(size) || size < 0 || size > 134217728 || typeof expectedRevision !== "string" || !expectedRevision)
        throw error("INVALID_PARAMS", "Для записи требуются размер и ревизия.");
      const signal = signalFor(caller);
      const lease = await open("files.openWrite", { ...target, size, expectedRevision }, signal);
      let offset = 0, buffered = 0;
      const buffer = new Uint8Array(Math.min(size, lease.chunkSize));
      try {
        for await (const bytes of cancellableInput(input,signal)) {
          signal.throwIfAborted();
          if (!(bytes instanceof Uint8Array) || offset + buffered + bytes.length > size) throw error("INVALID_PARAMS", "Лишние байты.");
          for (let pos = 0; pos < bytes.length;) {
            const take = Math.min(buffer.length - buffered, bytes.length - pos);
            buffer.set(bytes.subarray(pos, pos + take), buffered); pos += take; buffered += take;
            if (buffered === buffer.length || offset + buffered === size) {
              await chunk(lease, offset, signal, buffer.subarray(0, buffered));
              offset += buffered; buffered = 0;
            }
          }
        }
        if (offset !== size) throw error("INCOMPLETE", "Запись не завершена.");
        signal.throwIfAborted();
        try { return await request("files.commit", { lease: lease.lease }); }
        catch (e) {
          if (["TIMEOUT", "CLIENT_CLOSED", "ABORTED", "STALE_SESSION"].includes(e.code))
            throw error("WRITE_OUTCOME_UNKNOWN", "Перечитайте файл перед повторной записью.");
          throw e;
        }
      } finally { await close(lease.lease); }
    }
    async function read(target, options) {
      if (target.kind === "range") return request("excel.readRange", target, signalFor(options?.signal));
      const stream = await readStream(target, options);
      const bytes = new Uint8Array(stream.size);
      let cursor = 0;
      for await (const part of stream) { bytes.set(part, cursor); cursor += part.length; }
      return { bytes, revision: stream.revision };
    }
    async function readText(target, {signal, maxBytes = 1048576} = {}) {
      const stream = await readStream(target,{signal});
      try {
        if (stream.size > maxBytes) throw error("LIMIT_EXCEEDED","Текст превышает лимит редактора.");
        const decoder = new TextDecoder("utf-8",{fatal:true}), parts = [];
        for await (const bytes of stream) parts.push(decoder.decode(bytes,{stream:true}));
        parts.push(decoder.decode()); return {text:parts.join(""),revision:stream.revision};
      } finally { await stream.close(); }
    }
    async function write(target, value, expectedRevision, options) {
      if (!expectedRevision) throw error("INVALID_PARAMS", "Укажите ревизию.");
      if (target.kind === "range") return request("excel.writeRange", { ...target, values: value, expectedRevision }, signalFor(options?.signal));
      return writeStream(target, [value], value.byteLength, expectedRevision, options);
    }
    return Object.freeze({ read, write, readText, readStream, writeStream,
      async checkWrite(target,size,expectedRevision,{signal:caller}={}) {
        const lease=await open("files.openWrite",{...target,size,expectedRevision},signalFor(caller));await close(lease.lease);
      },
      attach: (kind, access, name) => request("resources.attach", { kind, access, ...(name && { name }) }, signalFor()),
      list: (target = {}) => request(target.binding ? "files.list" : "resources.list", target, signalFor()),
      mkdir: (binding,path) => request("files.mkdir", {binding,path}, signalFor()),
      detach: binding => request("resources.detach", { binding }, signalFor()),
      describe: binding => request("resources.describe", { binding }, signalFor()),
      async dispose() { scope.abort(); await Promise.all([...active].map(close)); }
    });
  }
  return { create, error };
});
