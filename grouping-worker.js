/* Runs grouping off the main thread so the page stays responsive. */

function canonicalSort(bills) {
  return bills.slice().sort((a, b) => a.paise - b.paise || a.rowNum - b.rowNum);
}

function billsByPaise(unusedSorted) {
  const map = new Map();
  for (const bill of unusedSorted) {
    if (!bill.paise || bill.paise > 0) {
      if (!map.has(bill.paise)) map.set(bill.paise, []);
      map.get(bill.paise).push(bill);
    }
  }
  return [...map.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([paise, list]) => ({ paise, bills: list }));
}

function findOneGroupK5(unusedSorted, targetPaise) {
  const n = unusedSorted.length;
  if (n < 5) return null;
  const pairMap = new Map();
  for (let i = 0; i < n; i++) {
    for (let j = i + 1; j < n; j++) {
      const sum = unusedSorted[i].paise + unusedSorted[j].paise;
      if (sum > targetPaise) continue;
      if (!pairMap.has(sum)) pairMap.set(sum, []);
      pairMap.get(sum).push([i, j]);
    }
  }
  for (let i = 0; i < n - 2; i++) {
    for (let j = i + 1; j < n - 1; j++) {
      for (let k = j + 1; k < n; k++) {
        const tsum = unusedSorted[i].paise + unusedSorted[j].paise + unusedSorted[k].paise;
        if (tsum >= targetPaise) continue;
        const need = targetPaise - tsum;
        const pairs = pairMap.get(need);
        if (!pairs) continue;
        for (const [a, b] of pairs) {
          if (a === i || a === j || a === k || b === i || b === j || b === k) continue;
          return [
            unusedSorted[a].billIndex,
            unusedSorted[b].billIndex,
            unusedSorted[i].billIndex,
            unusedSorted[j].billIndex,
            unusedSorted[k].billIndex,
          ].sort((x, y) => x - y);
        }
      }
    }
  }
  return null;
}

function findOneGroupAmountDFS(unusedSorted, k, targetPaise, nodeBudget) {
  const tiers = billsByPaise(unusedSorted).filter((t) => t.paise <= targetPaise);
  const chosen = [];
  let nodes = 0;

  function minPossible(start, need) {
    let sum = 0;
    let count = 0;
    for (let i = start; i < tiers.length && count < need; i++) {
      const take = Math.min(tiers[i].bills.length, need - count);
      sum += take * tiers[i].paise;
      count += take;
    }
    return count === need ? sum : Infinity;
  }

  function maxPossible(start, need) {
    const list = [];
    for (let i = tiers.length - 1; i >= 0; i--) {
      for (let j = 0; j < tiers[i].bills.length; j++) list.push(tiers[i].paise);
    }
    list.sort((a, b) => b - a);
    if (list.length < need) return -Infinity;
    return list.slice(0, need).reduce((s, v) => s + v, 0);
  }

  function rec(tierIndex, needBills, needPaise) {
    nodes += 1;
    if (nodes > nodeBudget.ref) return false;
    if (needBills === 0 && needPaise === 0) return true;
    if (needBills < 0 || needPaise < 0 || tierIndex >= tiers.length) return false;
    if (minPossible(tierIndex, needBills) > needPaise) return false;
    if (maxPossible(tierIndex, needBills) < needPaise) return false;

    const { paise, bills } = tiers[tierIndex];
    const maxTake = Math.min(bills.length, needBills, Math.floor(needPaise / paise));
    for (let take = maxTake; take >= 0; take--) {
      const slice = bills.slice(0, take);
      for (const b of slice) chosen.push(b);
      if (rec(tierIndex + 1, needBills - take, needPaise - take * paise)) return true;
      for (let t = 0; t < take; t++) chosen.pop();
    }
    return false;
  }

  if (!rec(0, k, targetPaise)) return null;
  return chosen.map((b) => b.billIndex).sort((a, b) => a - b);
}

function findOneGroup(unusedSorted, k, targetPaise) {
  if (unusedSorted.length < k) return null;
  if (k === 5 && unusedSorted.length <= 400) {
    const k5 = findOneGroupK5(unusedSorted, targetPaise);
    if (k5) return k5;
  }
  const budget = { ref: 800_000 };
  const dfs = findOneGroupAmountDFS(unusedSorted, k, targetPaise, budget);
  if (dfs) return dfs;
  return null;
}

function greedyGroups(bills, k, targetPaise, deadline) {
  let unused = canonicalSort(bills);
  const groups = [];
  while (unused.length >= k) {
    if (performance.now() > deadline) break;
    const found = findOneGroup(unused, k, targetPaise);
    if (!found) break;
    groups.push({ indices: found });
    const rem = new Set(found);
    unused = unused.filter((b) => !rem.has(b.billIndex));
    unused = canonicalSort(unused);
  }
  return { groups, unused };
}

function verifyGroups(groups, billByIndex, k, targetPaise) {
  const used = new Set();
  for (const g of groups) {
    if (g.indices.length !== k) return false;
    let sum = 0;
    for (const idx of g.indices) {
      if (used.has(idx)) return false;
      used.add(idx);
      sum += billByIndex.get(idx).paise;
    }
    if (sum !== targetPaise) return false;
  }
  return true;
}

function findMaxDisjointGroups(bills, k, targetPaise) {
  const t0 = performance.now();
  const deadline = t0 + 120_000;
  const billByIndex = new Map(bills.map((b) => [b.billIndex, b]));
  const sorted = canonicalSort(bills);
  let { groups, unused } = greedyGroups(sorted, k, targetPaise, deadline);
  unused = canonicalSort(unused);
  if (!verifyGroups(groups, billByIndex, k, targetPaise)) {
    throw new Error("Verification failed");
  }
  return { groups, remaining: unused, solveMs: Math.round(performance.now() - t0) };
}

self.onmessage = (event) => {
  try {
    const { bills, k, targetPaise } = event.data;
    const result = findMaxDisjointGroups(bills, k, targetPaise);
    self.postMessage(result);
  } catch (error) {
    self.postMessage({ error: error.message || String(error) });
  }
};