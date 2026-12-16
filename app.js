/* Bill Grouping Engine — 100% client-side, deterministic integer-paise grouping */

const state = {
  fileName: "",
  sheetName: "",
  rawMatrix: [],
  columns: [],
  amountCol: 0,
  knoCol: 0,
  deptCol: -1,
  useRowAsKno: false,
  allRows: [],
  validBills: [],
  groups: [],
  remaining: [],
  runLog: [],
  lastSolveMs: 0,
};

const $ = (id) => document.getElementById(id);

function cleanAmount(raw) {
  if (raw === null || raw === undefined || raw === "") return null;
  if (typeof raw === "number") {
    if (!Number.isFinite(raw)) return null;
    return Math.round(raw * 100);
  }
  let s = String(raw).replace(/[₹,\s]/g, "").trim();
  if (!s) return null;
  const n = Number(s);
  if (!Number.isFinite(n)) return null;
  return Math.round(n * 100);
}

function paiseToRupee(p) {
  return (p / 100).toFixed(2);
}

function isMostlyNumericRow(row) {
  let numeric = 0;
  let knoLike = 0;
  for (const cell of row) {
    const s = String(cell).trim();
    if (!s) continue;
    const digits = s.replace(/\D/g, "");
    if (/^\d{9,15}$/.test(digits)) knoLike++;
    const p = cleanAmount(cell);
    if (p !== null && p > 0) numeric++;
  }
  return knoLike + numeric >= Math.max(1, row.filter((c) => String(c).trim()).length - 1);
}

function stripMetadata(matrix) {
  const out = [];
  for (const row of matrix) {
    const lead = String(row[0] ?? "").trim().toLowerCase();
    if (lead.includes("left out records")) continue;
    if (row.every((c) => String(c).trim() === "")) continue;
    out.push(row);
  }
  return out;
}

function matrixToColumns(matrix) {
  if (!matrix.length) return { columns: [], dataStart: 0 };
  const headerless = isMostlyNumericRow(matrix[0]);
  const width = Math.max(...matrix.map((r) => r.length));
  const labels = [];
  for (let i = 0; i < width; i++) {
    labels.push(`Column ${String.fromCharCode(65 + i)}`);
  }
  if (!headerless) {
    for (let i = 0; i < width; i++) {
      const h = String(matrix[0][i] ?? "").trim();
      labels[i] = h || labels[i];
    }
    return { columns: labels, dataStart: 1 };
  }
  for (let i = 0; i < width; i++) labels[i] = `Column ${String.fromCharCode(65 + i)}`;
  return { columns: labels, dataStart: 0 };
}

function detectColumns(matrix, dataStart, labels) {
  const sample = matrix.slice(dataStart, Math.min(matrix.length, dataStart + 120));
  const cols = labels.length;
  let knoCol = 0;
  let amountCol = 0;
  let bestKno = -1;
  let bestAmt = -1;

  for (let c = 0; c < cols; c++) {
    let knoScore = 0;
    let amtScore = 0;
    for (const row of sample) {
      const v = row[c];
      const s = String(v ?? "").trim();
      const digits = s.replace(/\D/g, "");
      if (/^\d{9,15}$/.test(digits)) knoScore += 3;
      const p = cleanAmount(v);
      if (p !== null && p > 0 && p < 1_000_000_000) {
        if (digits.length >= 9 && digits.length <= 15 && Number(digits) === p / 100) {
          /* skip kno mistaken as amount */
        } else if (digits.length < 9 || p < 100_000_000) {
          amtScore += 2;
        }
      }
    }
    if (knoScore > bestKno) {
      bestKno = knoScore;
      knoCol = c;
    }
    if (amtScore > bestAmt) {
      bestAmt = amtScore;
      amountCol = c;
    }
  }
  if (amountCol === knoCol) {
    for (let c = 0; c < cols; c++) {
      if (c === knoCol) continue;
      const p = cleanAmount(sample[0]?.[c]);
      if (p !== null && p > 0) {
        amountCol = c;
        break;
      }
    }
  }
  let deptCol = -1;
  let bestDept = -1;
  const deptHints = /department|subdivision|distributor|discom|vibhag|division|circle|company|jdvvnl|name/i;
  for (let c = 0; c < cols; c++) {
    if (c === knoCol || c === amountCol) continue;
    const label = labels[c] || "";
    let score = 0;
    if (deptHints.test(label)) score += 8;
    let texty = 0;
    let total = 0;
    for (const row of sample) {
      const s = String(row[c] ?? "").trim();
      if (!s) continue;
      total += 1;
      if (cleanAmount(s) === null && !/^\d{9,15}$/.test(s.replace(/\D/g, ""))) texty += 1;
    }
    if (total > 0) score += Math.round((texty / total) * 5);
    if (score > bestDept) {
      bestDept = score;
      deptCol = c;
    }
  }
  if (bestDept < 3) deptCol = -1;
  return { knoCol, amountCol, deptCol };
}

function parseMatrix(matrix, knoCol, amountCol, dataStart, useRowAsKno, deptCol) {
  const width = state.columns.length;
  const bills = [];
  for (let r = dataStart; r < matrix.length; r++) {
    const row = matrix[r];
    const paise = cleanAmount(row[amountCol]);
    if (paise === null || paise <= 0) continue;
    let kno = useRowAsKno ? String(r + 1) : String(row[knoCol] ?? "").trim() || `R${r + 1}`;
    const rowCells = [];
    for (let c = 0; c < width; c++) rowCells[c] = row[c] ?? "";
    const dept =
      deptCol >= 0 ? String(row[deptCol] ?? "").trim() : "";
    bills.push({
      billIndex: r,
      rowNum: r + 1,
      kno,
      dept,
      paise,
      rowCells,
    });
  }
  return bills;
}

function canonicalSort(bills) {
  return [...bills].sort((a, b) => a.paise - b.paise || a.rowNum - b.rowNum);
}

function comboKey(indices) {
  return indices.join(",");
}

function buildCombos(bills, size, startIdx = 0) {
  const results = [];
  const n = bills.length;
  const rec = (pos, left, picked) => {
    if (left === 0) {
      let sum = 0;
      for (const i of picked) sum += bills[i].paise;
      results.push({ indices: picked.map((i) => bills[i].billIndex), localIdx: [...picked], sum });
      return;
    }
    for (let i = pos; i <= n - left; i++) {
      picked.push(i);
      rec(i + 1, left - 1, picked);
      picked.pop();
    }
  };
  rec(startIdx, size, []);
  return results;
}

function billsByPaise(unusedSorted) {
  const map = new Map();
  for (const bill of unusedSorted) {
    if (!map.has(bill.paise)) map.set(bill.paise, []);
    map.get(bill.paise).push(bill);
  }
  return [...map.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([paise, list]) => ({ paise, bills: list }));
}

function findOneGroupAmountDFS(unusedSorted, k, targetPaise) {
  const tiers = billsByPaise(unusedSorted);
  const chosen = [];

  function rec(tierIndex, needBills, needPaise) {
    if (needBills === 0 && needPaise === 0) return true;
    if (needBills < 0 || needPaise < 0 || tierIndex >= tiers.length) return false;
    const { paise, bills } = tiers[tierIndex];
    const maxTake = Math.min(bills.length, needBills, paise > 0 ? Math.floor(needPaise / paise) : 0);
    for (let take = maxTake; take >= 0; take--) {
      const slice = bills.slice(0, take);
      for (const b of slice) chosen.push(b);
      if (rec(tierIndex + 1, needBills - take, needPaise - take * paise)) return true;
      for (let i = 0; i < take; i++) chosen.pop();
    }
    return false;
  }

  if (!rec(0, k, targetPaise)) return null;
  return chosen.map((b) => b.billIndex).sort((a, b) => a - b);
}

function findOneGroup(unusedSorted, k, targetPaise) {
  if (unusedSorted.length < k) return null;
  const fast = findOneGroupAmountDFS(unusedSorted, k, targetPaise);
  if (fast) return fast;
  if (unusedSorted.length <= 90) return findOneGroupMITM(unusedSorted, k, targetPaise);
  return null;
}

function findOneGroupMITM(unusedSorted, k, targetPaise) {
  const n = unusedSorted.length;
  if (n < k) return null;
  const leftSize = Math.floor(k / 2);
  const rightSize = k - leftSize;
  const leftMap = new Map();

  const enumerate = (start, need, picked, store) => {
    if (need === 0) {
      let sum = 0;
      const gidx = [];
      for (const i of picked) {
        sum += unusedSorted[i].paise;
        gidx.push(unusedSorted[i].billIndex);
      }
      if (sum > targetPaise) return;
      const key = sum;
      const canon = [...gidx].sort((a, b) => a - b).join(",");
      const existing = store.get(key);
      if (!existing || canon < existing.canon) {
        store.set(key, { picked: [...picked], gidx, canon });
      }
      return;
    }
    for (let i = start; i <= n - need; i++) {
      picked.push(i);
      enumerate(i + 1, need - 1, picked, store);
      picked.pop();
    }
  };
  enumerate(0, leftSize, [], leftMap);

  const tryMatch = (start, need, picked) => {
    if (need === 0) {
      let sum = 0;
      for (const i of picked) sum += unusedSorted[i].paise;
      const left = leftMap.get(targetPaise - sum);
      if (!left) return null;
      for (const i of picked) {
        if (left.picked.includes(i)) return null;
      }
      return [...left.gidx, ...picked.map((i) => unusedSorted[i].billIndex)].sort((a, b) => a - b);
    }
    for (let i = start; i <= n - need; i++) {
      picked.push(i);
      const found = tryMatch(i + 1, need - 1, picked);
      if (found) return found;
      picked.pop();
    }
    return null;
  };
  return tryMatch(0, rightSize, []);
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

function greedyGroups(bills, k, targetPaise) {
  const billByIndex = new Map(bills.map((b) => [b.billIndex, b]));
  let unused = canonicalSort(bills);
  const groups = [];
  while (unused.length >= k) {
    const found = findOneGroup(unused, k, targetPaise);
    if (!found) break;
    groups.push({ indices: found });
    const rem = new Set(found);
    unused = unused.filter((b) => !rem.has(b.billIndex));
    unused = canonicalSort(unused);
  }
  return { groups, unused, billByIndex };
}

function tryFormGroupFromPool(pool, k, targetPaise) {
  const sorted = canonicalSort(pool);
  return findOneGroup(sorted, k, targetPaise);
}

function swapOptimize(allBills, groups, unused, k, targetPaise) {
  if (allBills.length > 200) return { groups, unused };
  const billByIndex = new Map(allBills.map((b) => [b.billIndex, b]));
  let improved = true;
  let passes = 0;
  while (improved && passes < 12) {
    passes += 1;
    improved = false;
    const unusedSet = new Set(unused.map((b) => b.billIndex));

    for (let gi = 0; gi < groups.length && !improved; gi++) {
      const g = groups[gi];
      for (let ui = 0; ui < unused.length && !improved; ui++) {
        const ub = unused[ui];
        for (let sj = 0; sj < g.indices.length && !improved; sj++) {
          const outIdx = g.indices[sj];
          const newG = g.indices.filter((x) => x !== outIdx);
          newG.push(ub.billIndex);
          newG.sort((a, b) => a - b);
          let sum = 0;
          for (const idx of newG) sum += billByIndex.get(idx).paise;
          if (sum !== targetPaise || newG.length !== k) continue;
          const newUnused = unused.filter((b) => b.billIndex !== ub.billIndex);
          newUnused.push(billByIndex.get(outIdx));
          const extra = tryFormGroupFromPool(newUnused, k, targetPaise);
          if (extra) {
            groups[gi] = { indices: newG };
            const remSet = new Set(extra);
            unused = newUnused.filter((b) => !remSet.has(b.billIndex));
            groups.push({ indices: extra });
            improved = true;
          }
        }
      }
    }

    for (let gi = 0; gi < groups.length && !improved; gi++) {
      for (let gj = gi + 1; gj < groups.length && !improved; gj++) {
        const g1 = groups[gi];
        const g2 = groups[gj];
        for (let a = 0; a < g1.indices.length && !improved; a++) {
          for (let b = a + 1; b < g1.indices.length && !improved; b++) {
            for (let c = 0; c < g2.indices.length && !improved; c++) {
              for (let d = c + 1; d < g2.indices.length && !improved; d++) {
                const out = new Set([g1.indices[a], g1.indices[b], g2.indices[c], g2.indices[d]]);
                const ng1 = g1.indices.filter((x) => !out.has(x));
                const ng2 = g2.indices.filter((x) => !out.has(x));
                if (ng1.length !== k - 2 || ng2.length !== k - 2) continue;
                const pool = [...unused, ...[...out].map((idx) => billByIndex.get(idx))];
                const extra = tryFormGroupFromPool(pool, k, targetPaise);
                if (!extra) continue;
                const usedExtra = new Set(extra);
                const after = pool.filter((b) => !usedExtra.has(b.billIndex));
                const fill1 = tryFormGroupFromPool(after, k, targetPaise);
                if (!fill1) continue;
                const usedA = new Set([...usedExtra, ...fill1]);
                const afterB = after.filter((b) => !usedA.has(b.billIndex));
                const fill2 = tryFormGroupFromPool(afterB, k, targetPaise);
                if (!fill2) continue;
                groups[gi] = { indices: fill1 };
                groups[gj] = { indices: fill2 };
                groups.push({ indices: extra });
                const allGrouped = new Set(groups.flatMap((gr) => gr.indices));
                unused = canonicalSort(allBills.filter((b) => !allGrouped.has(b.billIndex)));
                improved = true;
              }
            }
          }
        }
      }
    }
  }
  return { groups, unused };
}

function findMaxDisjointGroups(bills, k, targetPaise) {
  const t0 = performance.now();
  const sortedBills = canonicalSort(bills);
  let { groups, unused, billByIndex } = greedyGroups(sortedBills, k, targetPaise);
  ({ groups, unused } = swapOptimize(sortedBills, groups, unused, k, targetPaise));
  unused = canonicalSort(unused);
  if (!verifyGroups(groups, billByIndex, k, targetPaise)) {
    throw new Error("Internal verification failed — groups are not exact disjoint partitions.");
  }
  state.lastSolveMs = Math.round(performance.now() - t0);
  return { groups, remaining: unused };
}

function hashResult(groups, k, targetPaise) {
  const parts = groups
    .map((g) => [...g.indices].sort((a, b) => a - b).join("-"))
    .sort()
    .join("|");
  const payload = `${k}:${targetPaise}:${parts}`;
  let h = 2166136261;
  for (let i = 0; i < payload.length; i++) {
    h ^= payload.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `GRP-${(h >>> 0).toString(16).toUpperCase().padStart(8, "0")}`;
}

function setBusy(on, message) {
  const el = $("busyOverlay");
  if (!el) return;
  el.classList.toggle("hidden", !on);
  const label = el.querySelector("[data-busy-msg]");
  if (label) label.textContent = message || "Working…";
}

function loadXlsxScript() {
  if (window.XLSX) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
    script.async = true;
    script.onload = () => resolve();
    script.onerror = () => reject(new Error("SheetJS (xlsx) CDN failed to load. Check network."));
    document.head.appendChild(script);
  });
}

function runGroupingInWorker(bills, k, targetPaise) {
  return new Promise((resolve, reject) => {
    const worker = new Worker("grouping-worker.js");
    worker.onmessage = (event) => {
      worker.terminate();
      const data = event.data;
      if (data?.error) reject(new Error(data.error));
      else resolve(data);
    };
    worker.onerror = (err) => {
      worker.terminate();
      reject(err);
    };
    worker.postMessage({ bills, k, targetPaise });
  });
}

async function runGrouping(mode) {
  const k = parseInt($("billsPerGroup").value, 10);
  const targetRupees = Number($("groupTotal").value);
  if (!Number.isFinite(k) || k < 1 || k > 20) {
    alert("Bills per group must be 1–20");
    return;
  }
  if (!Number.isFinite(targetRupees) || targetRupees <= 0) {
    alert("Enter a valid group total in ₹");
    return;
  }
  const targetPaise = Math.round(targetRupees * 100);
  const round =
    mode === "remaining" && state.groups.length
      ? Math.max(...state.groups.map((g) => g.round || 1)) + 1
      : 1;

  let pool =
    mode === "remaining"
      ? canonicalSort(state.remaining.length ? state.remaining : [])
      : canonicalSort(state.validBills);

  if (mode === "fresh") {
    state.groups = [];
    state.remaining = [];
    pool = canonicalSort(state.validBills);
  }

  if (pool.length < k) {
    alert(`Not enough bills (${pool.length}) for group size ${k}`);
    return;
  }

  setBusy(true, "Grouping… (background worker)");
  let groups;
  let remaining;
  let solveMs = 0;
  try {
    const out = await runGroupingInWorker(pool, k, targetPaise);
    groups = out.groups;
    remaining = out.remaining;
    solveMs = out.solveMs ?? 0;
    state.lastSolveMs = solveMs;
  } catch (err) {
    setBusy(false);
    alert(err?.message || "Grouping failed");
    return;
  } finally {
    setBusy(false);
  }
  const stamped = groups.map((g, i) => ({
    ...g,
    groupNo: state.groups.length + i + 1,
    round,
  }));
  state.groups = mode === "remaining" ? [...state.groups, ...stamped] : stamped;
  const used = new Set(state.groups.flatMap((g) => g.indices));
  state.remaining = canonicalSort(state.validBills.filter((b) => !used.has(b.billIndex)));

  const resultId = hashResult(
    state.groups.map((g) => ({ indices: g.indices })),
    k,
    targetPaise
  );
  state.runLog.unshift({
    time: new Date().toLocaleString(),
    mode,
    target: `${k} × ₹${targetRupees}`,
    groups: stamped.length,
    resultId,
    ms: state.lastSolveMs,
  });
  renderDashboard(resultId, k, targetPaise);
  $("btnRemaining").disabled = state.remaining.length < k;
}

function renderDashboard(resultId, k, targetPaise) {
  const groupedCount = state.groups.reduce((s, g) => s + g.indices.length, 0);
  const billByIndex = new Map(state.validBills.map((b) => [b.billIndex, b]));
  $("kpiGroups").textContent = state.groups.length;
  $("kpiGrouped").textContent = `${groupedCount} / ${state.validBills.length}`;
  $("kpiRemaining").textContent = state.remaining.length;
  $("kpiResultId").textContent = resultId;

  $("logBody").innerHTML = state.runLog
    .map(
      (r) => `<tr class="border-b border-slate-200 text-sm">
      <td class="py-1 pr-2">${r.time}</td>
      <td class="py-1 pr-2">${r.mode}</td>
      <td class="py-1 pr-2">${r.target}</td>
      <td class="py-1 pr-2">${r.groups}</td>
      <td class="py-1 font-mono text-indigo-700">${r.resultId}</td>
      <td class="py-1">${r.ms}ms</td>
    </tr>`
    )
    .join("");

  const groupedHtml = state.groups
    .map((g) => {
      const rows = g.indices
        .map((idx) => {
          const b = billByIndex.get(idx);
          const deptCell = state.deptCol >= 0 ? `<td>${b.dept || ""}</td>` : "";
          return `<tr><td class="py-1">${g.groupNo}</td><td>${g.round}</td><td>${b.kno}</td>${deptCell}<td>${b.rowNum}</td><td class="text-right">₹${paiseToRupee(b.paise)}</td></tr>`;
        })
        .join("");
      const sum = g.indices.reduce((s, idx) => s + billByIndex.get(idx).paise, 0);
      return `<details class="mb-2 rounded-lg border border-slate-200 bg-white p-3" open>
        <summary class="cursor-pointer font-semibold text-indigo-800">Group ${g.groupNo} · Round ${g.round} · ${g.indices.length} bills · ₹${paiseToRupee(sum)}</summary>
        <table class="mt-2 w-full text-sm"><thead><tr class="text-left text-slate-500"><th>#</th><th>Rd</th><th>KNO</th>${state.deptCol >= 0 ? "<th>Department</th>" : ""}<th>Row</th><th>₹</th></tr></thead><tbody>${rows}</tbody></table>
      </details>`;
    })
    .join("");
  $("tabGrouped").innerHTML = groupedHtml || '<p class="text-slate-500">No groups yet.</p>';

  $("tabRemaining").innerHTML =
    `<table class="w-full text-sm"><thead><tr class="text-left text-slate-500 border-b"><th>Sr</th><th>KNO</th>${state.deptCol >= 0 ? "<th>Department</th>" : ""}<th>Row</th><th class="text-right">₹</th></tr></thead><tbody>` +
    state.remaining
      .map(
        (b, i) =>
          `<tr class="border-b border-slate-100"><td>${i + 1}</td><td>${b.kno}</td>${state.deptCol >= 0 ? `<td>${b.dept || ""}</td>` : ""}<td>${b.rowNum}</td><td class="text-right">₹${paiseToRupee(b.paise)}</td></tr>`
      )
      .join("") +
    `</tbody></table>`;
}

function exportExtraColumnIndexes() {
  const reserved = new Set([state.amountCol, state.knoCol]);
  if (state.deptCol >= 0) reserved.add(state.deptCol);
  return state.columns.map((_, i) => i).filter((i) => !reserved.has(i));
}

function exportHeaderRow() {
  const hasDept = state.deptCol >= 0;
  const header = ["KNO"];
  if (hasDept) header.push("Department");
  header.push("Bill Amount (₹)");
  for (const i of exportExtraColumnIndexes()) header.push(state.columns[i]);
  return header;
}

function exportBillRow(bill) {
  const hasDept = state.deptCol >= 0;
  const row = [bill.kno];
  if (hasDept) row.push(bill.dept || "");
  row.push(Number(paiseToRupee(bill.paise)));
  for (const i of exportExtraColumnIndexes()) row.push(bill.rowCells?.[i] ?? "");
  return row;
}

function buildBillGroupsSheetAoa() {
  const billByIndex = new Map(state.validBills.map((b) => [b.billIndex, b]));
  const rows = [];

  for (const g of state.groups) {
    rows.push([`Group ${g.groupNo}`]);
    rows.push(exportHeaderRow());
    for (const idx of [...g.indices].sort((a, b) => a - b)) {
      rows.push(exportBillRow(billByIndex.get(idx)));
    }
    const sumPaise = g.indices.reduce((s, idx) => s + billByIndex.get(idx).paise, 0);
    rows.push([`Group ${g.groupNo} Total`, `${g.indices.length} Bills`, Number(paiseToRupee(sumPaise))]);
    rows.push([]);
  }

  const leftCount = state.remaining.length;
  rows.push([`Remaining Bills (Leftover) — ${leftCount}`]);
  rows.push(exportHeaderRow());
  for (const bill of state.remaining) {
    rows.push(exportBillRow(bill));
  }
  return rows;
}

async function exportWorkbook() {
  if (!state.validBills.length) {
    alert("Upload a file first.");
    return;
  }
  if (!state.groups.length && !state.remaining.length) {
    alert("Run grouping first.");
    return;
  }
  try {
    await loadXlsxScript();
  } catch (err) {
    alert(err.message);
    return;
  }
  const k = parseInt($("billsPerGroup").value, 10);
  const targetRupees = Number($("groupTotal").value);
  const sheetRows = buildBillGroupsSheetAoa();
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheetRows), "Bill_Groups");
  const fname = `Grouped_Bills_${targetRupees}_${k}Bills.xlsx`;
  XLSX.writeFile(wb, fname);
}

function refreshPreview() {
  const billByIndex = new Map();
  state.validBills = parseMatrix(
    state.rawMatrix,
    state.knoCol,
    state.amountCol,
    state.dataStart,
    state.useRowAsKno,
    state.deptCol
  );
  const preview = state.rawMatrix.slice(state.dataStart, state.dataStart + 5);
  const thead = state.columns
    .map(
      (c, i) =>
        `<th class="px-2 py-1 text-left whitespace-nowrap ${i === state.amountCol ? "bg-emerald-100" : i === state.knoCol && !state.useRowAsKno ? "bg-sky-100" : i === state.deptCol ? "bg-amber-100" : ""}">${c}${i === state.amountCol ? " (₹)" : i === state.knoCol ? " (KNO)" : i === state.deptCol ? " (Department)" : ""}</th>`
    )
    .join("");
  const tbody = preview
    .map(
      (row) =>
        `<tr class="border-t">${state.columns
          .map((_, i) => `<td class="px-2 py-1 text-sm">${row[i] ?? ""}</td>`)
          .join("")}</tr>`
    )
    .join("");
  $("previewTable").innerHTML = `<table class="w-full text-xs"><thead><tr>${thead}</tr></thead><tbody>${tbody}</tbody></table>`;
  $("validCount").textContent = state.validBills.length;
  populateColumnDropdowns();
}

function populateColumnDropdowns() {
  const amt = $("amountColSelect");
  const kno = $("knoColSelect");
  const dept = $("deptColSelect");
  amt.innerHTML = state.columns.map((c, i) => `<option value="${i}" ${i === state.amountCol ? "selected" : ""}>${c}</option>`).join("");
  kno.innerHTML =
    `<option value="-1" ${state.useRowAsKno ? "selected" : ""}>Auto Row #</option>` +
    state.columns.map((c, i) => `<option value="${i}" ${!state.useRowAsKno && i === state.knoCol ? "selected" : ""}>${c}</option>`).join("");
  if (dept) {
    dept.innerHTML =
      `<option value="-1" ${state.deptCol < 0 ? "selected" : ""}>None</option>` +
      state.columns.map((c, i) => `<option value="${i}" ${i === state.deptCol ? "selected" : ""}>${c}</option>`).join("");
  }
}

async function loadWorkbook(buffer, name) {
  setBusy(true, "Reading Excel…");
  try {
    await loadXlsxScript();
  } catch (err) {
    setBusy(false);
    alert(err.message);
    return;
  }
  const data = new Uint8Array(buffer);
  const wb = XLSX.read(data, { type: "array" });
  const sheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const matrix = stripMetadata(XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" }));
  const { columns, dataStart } = matrixToColumns(matrix);
  const det = detectColumns(matrix, dataStart, columns);
  state.fileName = name;
  state.sheetName = sheetName;
  state.rawMatrix = matrix;
  state.columns = columns;
  state.dataStart = dataStart;
  state.amountCol = det.amountCol;
  state.knoCol = det.knoCol;
  state.deptCol = det.deptCol ?? -1;
  state.useRowAsKno = false;
  state.groups = [];
  state.remaining = [];
  state.runLog = [];
  $("fileMeta").classList.remove("hidden");
  $("fileName").textContent = name;
  $("sheetName").textContent = sheetName;
  $("rowCount").textContent = matrix.length - dataStart;
  refreshPreview();
  setBusy(false);
}

function loadSample550() {
  setBusy(true, "Building 550 sample bills…");
  const matrix = [];
  const knoBase = 320425025451;
  for (let i = 0; i < 550; i++) {
    const amt = 4000;
    matrix.push(["JDVVNL", String(knoBase + i), amt]);
  }
  state.fileName = "Sample_550_Bills.xlsx";
  state.sheetName = "Sheet1";
  state.rawMatrix = stripMetadata(matrix);
  state.columns = ["Column A", "Column B", "Column C"];
  state.dataStart = 0;
  state.amountCol = 2;
  state.knoCol = 1;
  state.deptCol = 0;
  state.useRowAsKno = false;
  state.groups = [];
  state.remaining = [];
  state.runLog = [];
  $("fileMeta").classList.remove("hidden");
  $("fileName").textContent = state.fileName;
  $("sheetName").textContent = state.sheetName;
  $("rowCount").textContent = "550";
  refreshPreview();
  setBusy(false);
}

function wireUI() {
  const input = $("fileInput");
  input.addEventListener("click", () => {
    input.value = "";
  });
  input.addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    loadWorkbook(buf, file.name);
  });

  const drop = $("dropZone");
  drop.addEventListener("dragover", (e) => {
    e.preventDefault();
    drop.classList.add("border-indigo-500", "bg-indigo-50");
  });
  drop.addEventListener("dragleave", () => drop.classList.remove("border-indigo-500", "bg-indigo-50"));
  drop.addEventListener("drop", async (e) => {
    e.preventDefault();
    drop.classList.remove("border-indigo-500", "bg-indigo-50");
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    input.value = "";
    const buf = await file.arrayBuffer();
    loadWorkbook(buf, file.name);
  });
  drop.addEventListener("click", () => input.click());

  $("amountColSelect").addEventListener("change", (e) => {
    state.amountCol = parseInt(e.target.value, 10);
    refreshPreview();
  });
  $("knoColSelect").addEventListener("change", (e) => {
    const v = parseInt(e.target.value, 10);
    state.useRowAsKno = v === -1;
    if (!state.useRowAsKno) state.knoCol = v;
    refreshPreview();
  });
  $("deptColSelect")?.addEventListener("change", (e) => {
    const v = parseInt(e.target.value, 10);
    state.deptCol = v;
    refreshPreview();
  });

  $("btnSample").addEventListener("click", loadSample550);
  $("btnFresh").addEventListener("click", () => {
    void runGrouping("fresh");
  });
  $("btnRemaining").addEventListener("click", () => {
    void runGrouping("remaining");
  });
  $("btnDownload").addEventListener("click", exportWorkbook);

  document.querySelectorAll("[data-tab]").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("[data-tab]").forEach((b) => b.classList.remove("tab-active"));
      document.querySelectorAll("[data-panel]").forEach((p) => p.classList.add("hidden"));
      btn.classList.add("tab-active");
      $(btn.dataset.tab).classList.remove("hidden");
    });
  });

  if (window.lucide) lucide.createIcons();
  setBusy(false);
  $("pageLoader")?.classList.add("hidden");
}

document.addEventListener("DOMContentLoaded", wireUI);