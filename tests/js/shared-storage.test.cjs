const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const run = require("node:util").promisify(require("node:child_process").execFile);

test("two processes editing one revision produce one complete commit and one conflict (test broker)", async t => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), "rnow-revisions-"));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const worker = path.join(__dirname, "../support/storage-worker.cjs");
  const commit = async (rev, text) => JSON.parse((await run(process.execPath, [worker, root, String(rev), text])).stdout);
  assert.deepEqual(await commit(0, "base"), { revision: 1 });
  const writers = ["left", "right"];
  const receipts = await Promise.all(writers.map(text => commit(1, text)));
  const winner = receipts.findIndex(r => r.revision === 2);
  assert.notEqual(winner, -1);
  assert.deepEqual(receipts[1 - winner], { code: "CONFLICT" });
  assert.deepEqual(await commit(1, "stale retry"), { code: "CONFLICT" });
  assert.deepEqual(JSON.parse(await fs.readFile(path.join(root, "2.json"), "utf8")),
    { formatVersion: 1, revision: 2, text: writers[winner] });
  assert.deepEqual((await fs.readdir(root)).sort(), ["1.json", "2.json"]);
});
