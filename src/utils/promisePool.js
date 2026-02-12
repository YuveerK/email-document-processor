async function promisePool(items, concurrency, worker) {
  const results = new Array(items.length);
  let idx = 0;

  async function runOne() {
    while (idx < items.length) {
      const current = idx++;
      results[current] = await worker(items[current], current);
    }
  }

  const runners = Array.from({ length: Math.max(1, concurrency) }, () =>
    runOne(),
  );

  await Promise.all(runners);
  return results;
}

module.exports = { promisePool };
