/* Trusted, preloaded packages only. This registry is not a JavaScript sandbox. */
(function (root, createApi) {
  "use strict";
  const api = createApi();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNPackages = api;
})(typeof window !== "undefined" ? window : globalThis, function () {
  "use strict";

  const own = (object, key) => Object.prototype.hasOwnProperty.call(object, key);
  const idPattern = /^[a-z][a-z0-9]*(?:[.-][a-z0-9]+)*$/;
  const versionPattern = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?(?:\+[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?$/;
  const kinds = new Set(["library", "service", "plugin"]);

  function failure(code, message, details) {
    const error = new Error(message);
    error.name = "PackageError";
    error.code = code;
    if (details) error.details = Object.freeze(details);
    return error;
  }

  function record(value) {
    if (!value || typeof value !== "object" || Array.isArray(value)) return false;
    const prototype = Object.getPrototypeOf(value);
    return prototype === Object.prototype || prototype === null;
  }

  function exactVersion(value) {
    if (typeof value !== "string" || value.length > 96) return false;
    const match = versionPattern.exec(value);
    return !!match && (!match[4] || match[4].split(".").every(part => !/^\d+$/.test(part) || part === "0" || part[0] !== "0"));
  }

  function reference(value) {
    if (!record(value) || typeof value.id !== "string" || value.id.length > 120 ||
        !idPattern.test(value.id) || !exactVersion(value.version)) {
      throw failure("INVALID_PACKAGE", "Package reference requires a valid id and an exact semantic version.");
    }
    return Object.freeze({ id: value.id, version: value.version });
  }

  function key(ref) { return ref.id + "@" + ref.version; }

  function manifest(value) {
    const ref = reference(value);
    if (!kinds.has(value.kind)) throw failure("INVALID_PACKAGE", "Package kind must be library, service or plugin.");
    if (value.schemaVersion !== undefined && value.schemaVersion !== 1) {
      throw failure("INVALID_PACKAGE", "Unsupported package manifest schema.");
    }
    const input = value.dependencies === undefined ? {} : value.dependencies;
    if (!record(input)) throw failure("INVALID_PACKAGE", "Dependencies must map package ids to exact versions.");
    const dependencies = Object.create(null);
    for (const dependencyId of Object.keys(input).sort()) {
      const dependency = reference({ id: dependencyId, version: input[dependencyId] });
      dependencies[dependency.id] = dependency.version;
    }
    return Object.freeze({ schemaVersion: 1, id: ref.id, version: ref.version, kind: value.kind,
      dependencies: Object.freeze(dependencies) });
  }

  function createRegistry() {
    const packages = new Map();

    function lookup(ref) {
      const item = packages.get(key(ref));
      if (item) return item;
      const versions = Array.from(packages.values()).filter(entry => entry.manifest.id === ref.id)
        .map(entry => entry.manifest.version).sort();
      throw failure(versions.length ? "VERSION_NOT_FOUND" : "PACKAGE_NOT_FOUND",
        "Required package is not registered: " + key(ref) + ".", { required: key(ref), available: Object.freeze(versions) });
    }

    // Preflight the complete graph before running any package factory.
    function plan(input) {
      const ref = reference(input), result = [], visited = new Set(), visiting = new Set(), path = [];
      function visit(current) {
        const identity = key(current);
        if (visiting.has(identity)) {
          throw failure("DEPENDENCY_CYCLE", "Dependency cycle: " + path.concat(identity).join(" -> "),
            { path: Object.freeze(path.concat(identity)) });
        }
        if (visited.has(identity)) return;
        const item = lookup(current);
        visiting.add(identity); path.push(identity);
        for (const id of Object.keys(item.manifest.dependencies)) {
          const dependency = { id: id, version: item.manifest.dependencies[id] };
          const dependencyItem = lookup(dependency);
          if (dependencyItem.manifest.kind === "plugin" ||
              (item.manifest.kind === "library" && dependencyItem.manifest.kind !== "library")) {
            throw failure("DEPENDENCY_KIND", "Invalid dependency kind: " + identity + " -> " + key(dependency) + ".");
          }
          visit(dependency);
        }
        path.pop(); visiting.delete(identity); visited.add(identity); result.push(item.manifest);
      }
      visit(ref);
      return Object.freeze(result);
    }

    function createScope(options) {
      options = options || {};
      if (options.context !== undefined && !record(options.context)) {
        throw failure("INVALID_CONTEXT", "Scope context must be a plain object supplied by the trusted platform.");
      }
      const context = Object.freeze(Object.assign(Object.create(null), options.context || {}));
      const controller = new AbortController();
      const instances = new Map(), created = [];
      let state = "active", disposal;

      function assertActive() {
        if (state !== "active") throw failure("SCOPE_CLOSED", "Package scope is closing or closed.");
      }

      function instantiate(ref) {
        assertActive();
        const identity = key(ref);
        if (instances.has(identity)) return instances.get(identity);
        const item = lookup(ref);
        // Start on a microtask so the cache is populated before factory execution.
        const promise = Promise.resolve().then(async function () {
          assertActive();
          const imports = Object.create(null);
          for (const id of Object.keys(item.manifest.dependencies)) {
            imports[id] = await instantiate({ id: id, version: item.manifest.dependencies[id] });
          }
          assertActive();
          const environment = { imports: Object.freeze(imports), signal: controller.signal, package: item.manifest };
          // Libraries have no injected host context and can only depend on libraries.
          // This prevents accidental coupling, not deliberate access to window/globalThis.
          if (item.manifest.kind !== "library") environment.context = context;
          const instance = await item.factory(Object.freeze(environment));
          if (!record(instance) || !own(instance, "exports") || !instance.exports ||
              (typeof instance.exports !== "object" && typeof instance.exports !== "function") ||
              (instance.dispose !== undefined && typeof instance.dispose !== "function")) {
            throw failure("FACTORY_RESULT_INVALID", "Factory must return { exports: object, dispose?: function }: " + identity + ".");
          }
          created.push({ identity: identity, dispose: instance.dispose });
          assertActive();
          return instance.exports;
        });
        // Failed initialization is cached too; retries require a fresh scope.
        instances.set(identity, promise);
        return promise;
      }

      return Object.freeze({
        resolve: function (input) {
          try {
            assertActive();
            const ref = reference(input);
            plan(ref);
            return instantiate(ref);
          } catch (error) { return Promise.reject(error); }
        },
        dispose: function () {
          if (disposal) return disposal;
          state = "closing";
          // Publish the promise before firing abort listeners: a listener may re-enter dispose().
          disposal = Promise.resolve().then(async function () {
            // Factories must honor signal or finish. No false "closed" while code runs.
            await Promise.allSettled(Array.from(instances.values()));
            const errors = [];
            for (const item of created.slice().reverse()) {
              if (!item.dispose) continue;
              try { await item.dispose(); }
              catch (error) { errors.push({ package: item.identity, error: error }); }
            }
            instances.clear(); created.length = 0;
            state = errors.length ? "cleanup-failed" : "closed";
            if (errors.length) throw failure("DISPOSE_FAILED", "Some packages could not be cleaned up.",
              { failures: Object.freeze(errors.map(item => Object.freeze(item))) });
          });
          controller.abort();
          return disposal;
        },
        get state() { return state; }
      });
    }

    return Object.freeze({
      register: function (input, factory) {
        if (typeof factory !== "function") throw failure("INVALID_FACTORY", "A preloaded factory function is required.");
        const definition = manifest(input), identity = key(definition);
        if (packages.has(identity)) throw failure("DUPLICATE_PACKAGE", "Package version is already registered: " + identity + ".");
        packages.set(identity, { manifest: definition, factory: factory });
        return definition;
      },
      plan: plan,
      list: function () { return Object.freeze(Array.from(packages.values(), item => item.manifest)); },
      createScope: createScope
    });
  }

  return Object.freeze({ schemaVersion: 1, createRegistry: createRegistry });
});
