// Test-only equivalent of a per-resource compare-and-swap, using immutable local files.
// Two real processes can race to publish the same next revision. Only one link can win.
const fs = require("node:fs/promises");
const path = require("node:path");
const { randomUUID } = require("node:crypto");

async function commit(directory, expectedRevision, text) {
  const existing = (await fs.readdir(directory)).filter(name => /^\d+\.json$/.test(name));
  const current = Math.max(0, ...existing.map(name => Number.parseInt(name, 10)));
  if (current !== expectedRevision) return { code: "CONFLICT" };
  const revision = expectedRevision + 1;
  const file = path.join(directory, randomUUID() + ".tmp");
  await fs.writeFile(file, JSON.stringify({ formatVersion: 1, revision, text }), { flag: "wx" });
  try {
    await fs.link(file, path.join(directory, revision + ".json"));
    return { revision };
  } catch (error) {
    if (error.code === "EEXIST") return { code: "CONFLICT" };
    throw error;
  } finally { await fs.unlink(file); }
}
if (require.main === module) {
  const [directory, revision, text] = process.argv.slice(2);
  commit(directory, Number(revision), text).then(result => console.log(JSON.stringify(result)))
    .catch(error => { console.error(error.message); process.exitCode = 1; });
}
