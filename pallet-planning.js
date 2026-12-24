// 棧板排板核心邏輯（第一期預覽）
// 行為對齊 Excel .31 RunAll：BuildOrderBase_NoLot 單位換算、
// BuildOrderBase 效期 FIFO 分配、ExecutePalletLogic 整板/系列/散貨分配。
// 本模組為純函式，不寫入任何資料庫。

export function normalizeUnit(raw) {
  let u = String(raw ?? "箱").trim();
  const norm = u.replace(/[\s　]/g, "")
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .toUpperCase();
  if (norm === "KG" || norm === "公斤") return "KG";
  return u;
}

export function parseFileName(fileName) {
  const m = String(fileName || "").match(/\d{4}/);
  if (!m) return { vendor: "", shipDate: "" };
  return { vendor: String(fileName).slice(0, m.index).trim(), shipDate: m[0] };
}

export function specialBoxQty(name, boxList) {
  const n = String(name || "").toLowerCase();
  for (const b of boxList || []) {
    if (b.is_active === false) continue;
    if (b.keyword && n.includes(String(b.keyword).toLowerCase())) {
      return Number(b.packs_per_box) || 0;
    }
  }
  return 0;
}

function round2(v) { return Math.round(v * 100) / 100; }

// order: {item, code, name, unit, qty, barcode}
// product: {item_no,item_name,pack_qty,pallets_box_qty,cubic_per_box,gross_weight} 或 null
export function convertItem(order, product, boxList) {
  const origQty = Number(order.qty) || 0;
  const originUnit = normalizeUnit(order.unit);
  const base = {
    item: order.item ?? "", code: String(order.code || "").trim(),
    name: order.name || "", origQty, originUnit,
    barcode: order.barcode ? String(order.barcode).replace(/[\r\n\t]/g, "").trim().slice(0, 13) : "",
    status: "NOT_FOUND", shipUnit: originUnit, shipQty: origQty, eqCarton: 0,
    totalCubic: 0, totalWeight: 0, unitWeight: 0, unitCubic: 0,
    packsPerCarton: 1, stdPerPallet: 0, pickText: "", pieces: 0, totalPacks: origQty,
  };
  if (!product) {
    base.pickText = `${origQty}${originUnit}`;
    base.pieces = originUnit === "箱" ? Math.round(origQty) : 1;
    return base;
  }
  const packsPerCarton = Number(product.pack_qty) || 1;
  const masterPalletQty = Number(product.pallets_box_qty) || 0;
  const cubicPerCarton = Number(product.cubic_per_box) || 0;
  const weightPerCarton = Number(product.gross_weight) || 0;
  const stdPerPallet = masterPalletQty > 0 ? masterPalletQty
    : (cubicPerCarton > 0 ? Math.ceil(63.56 / cubicPerCarton) : 999);
  const packsPerBox = specialBoxQty(order.name, boxList);
  const hePacks = originUnit === "盒" ? packsPerBox : 0;
  const isOriginBox = originUnit === "箱";
  let shipUnit, shipQty, eqCarton, unitWeight, unitCubic;

  if (packsPerCarton === 1) {
    shipUnit = "袋"; shipQty = origQty; eqCarton = origQty;
    unitWeight = weightPerCarton; unitCubic = cubicPerCarton;
  } else if (/^A/i.test(base.code)) {
    shipUnit = "袋";
    shipQty = originUnit === "KG" && packsPerCarton > 0 ? origQty / packsPerCarton : origQty;
    eqCarton = shipQty;
    unitWeight = weightPerCarton; unitCubic = cubicPerCarton;
  } else if (packsPerBox > 0) {
    shipUnit = "盒";
    if (originUnit === "盒") {
      shipQty = origQty;
      eqCarton = origQty * packsPerBox / packsPerCarton;
    } else {
      shipQty = isOriginBox ? origQty : origQty / packsPerBox;
      eqCarton = isOriginBox ? origQty * (packsPerBox / packsPerCarton) : origQty / packsPerCarton;
    }
    unitWeight = round2(weightPerCarton / packsPerCarton * packsPerBox);
    unitCubic = cubicPerCarton / packsPerCarton * packsPerBox;
  } else {
    shipUnit = "箱";
    shipQty = isOriginBox ? origQty : origQty / packsPerCarton;
    eqCarton = shipQty;
    unitWeight = weightPerCarton; unitCubic = cubicPerCarton;
  }

  const totalPacks = isOriginBox ? origQty * packsPerCarton
    : (hePacks > 0 ? origQty * hePacks : origQty);

  let pickText = "", pieces = 0;
  if (/^A/i.test(base.code) || originUnit === "KG") {
    // 袋數無條件進位（至少 1 袋），與列印/寫入 segmentPick 一致
    pieces = shipQty > 0 ? Math.max(1, Math.ceil(shipQty - 1e-9)) : 0;
    pickText = `${pieces}袋`;
  } else if (shipUnit === "袋") {
    const bags = Math.floor(totalPacks + 0.0001);
    pickText = `${bags}袋`; pieces = bags;
  } else if (shipUnit === "盒") {
    const boxPacks = packsPerBox > 0 ? packsPerBox : 1;
    const crates = Math.floor(totalPacks / packsPerCarton);
    const rem = totalPacks - crates * packsPerCarton;
    const boxes = Math.floor(rem / boxPacks);
    const packs = Math.floor(rem - boxes * boxPacks + 0.5);
    const parts = [];
    if (crates > 0) parts.push(`${crates}箱`);
    if (boxes > 0) parts.push(`${boxes}盒`);
    if (packs > 0) parts.push(`${packs}包`);
    pickText = parts.length ? parts.join("+") : "0盒";
    pieces = crates + boxes + (packs > 0 ? 1 : 0);
  } else {
    const crates = Math.floor(totalPacks / packsPerCarton);
    const packs = Math.round(totalPacks - crates * packsPerCarton);
    const parts = [];
    if (crates > 0) parts.push(`${crates}箱`);
    if (packs > 0) parts.push(`${packs}包`);
    pickText = parts.length ? parts.join("+") : "0箱";
    pieces = crates + (packs > 0 ? 1 : 0);
  }

  return {
    ...base, status: "OK", shipUnit, shipQty, shipQtyFull: shipQty, eqCarton,
    totalCubic: eqCarton * cubicPerCarton, totalWeight: eqCarton * weightPerCarton,
    unitWeight, unitCubic, packsPerCarton, packsPerBox, weightPerCarton,
    stdPerPallet, pickText, pieces, totalPacks,
  };
}

// 效期 FIFO 分配（照效期表列順序，不排序，對齊 .31）
// lotsByCode: Map code -> [{expiry: Date|string, qty}]（會被消耗，傳入副本）
// 回傳每品項的效期拆列與警告
export function allocateLots(converted, lotsByCode, warnDays = 30, today = new Date()) {
  const warnings = [];
  const rows = [];
  for (const it of converted) {
    const stockNeed = it.totalPacks;
    let remaining = stockNeed;
    const coll = lotsByCode.get(it.code) || [];
    if (!coll.length) warnings.push(`${it.code} ${it.name} 無效期資料`);
    const itemRows = [];
    while (remaining > 1e-6) {
      let expiry = "", take;
      if (coll.length) {
        const lot = coll[0];
        expiry = lot.expiry;
        if (lot.qty >= remaining - 1e-6) {
          take = remaining;
          lot.qty -= remaining;
          if (lot.qty <= 1e-6) coll.shift();
          remaining = 0;
        } else {
          take = lot.qty;
          remaining -= lot.qty;
          coll.shift();
        }
      } else {
        take = remaining; remaining = 0;
      }
      const ratio = stockNeed > 0 ? take / stockNeed : 0;
      let daysLeft = null, warn = "";
      const d = expiry instanceof Date ? expiry : (expiry ? new Date(expiry) : null);
      if (d && !isNaN(d)) {
        daysLeft = Math.floor((d - new Date(today.getFullYear(), today.getMonth(), today.getDate())) / 86400000);
        if (daysLeft <= warnDays) warn = `效期不足 (${daysLeft}天)`;
      }
      itemRows.push({
        code: it.code, name: it.name, expiry: d && !isNaN(d) ? d : expiry,
        qty: take, origQty: ratio * it.origQty, daysLeft, warn,
      });
      if (warn) warnings.push(`${it.code} ${it.name} ${warn}`);
    }
    rows.push({ ...it, lots: itemRows });
  }
  return { rows, warnings };
}

export function seriesName(name) {
  const t = String(name || "").trim();
  if (/冬粉|粉絲|寬粉/.test(t)) return "冬粉類";
  if (t.includes("炊粉")) return "炊粉類";
  // 油品系列：香油/麻油（含胡麻油、黑麻油）/沙拉油集中同棧板優先；
  // 麻油辣腐乳非油品排除。須在「-」前綴判斷之前，南-香油才不會被歸南北坊。
  if (/香油|麻油|沙拉油/.test(t) && !t.includes("腐乳")) return "油品類";
  const d = t.indexOf("-");
  if (d > 0 && d <= 4) {
    const prefix = t.slice(0, d);
    if (!/\d/.test(prefix)) {
      if (prefix.includes("南")) return "南北坊";
      if (prefix === "青的農場") return "青"; // 青與青的農場合併為同一系列
      return prefix;
    }
  }
  return "ZZZ_NONE";
}

// 每板品項依實際放置單位重量由大到小排序：重的放下方、先撿重的。
// 有整箱（總包數達一箱）用每箱重；盒裝品不滿一箱用每盒重；
// 袋裝用每袋重；散包不滿一箱用每包重。
// 同重維持原序（stable，明確帶索引不依賴引擎排序穩定性）。
export function sortWeight(r) {
  if (!r) return 0;
  const wCarton = Number(r.weightPerCarton ?? r.unitWeight) || 0;
  const packsPerCarton = Number(r.packsPerCarton) || 1;
  const totalPacks = Number(r.totalPacks) || 0;
  if (totalPacks >= packsPerCarton) return wCarton;
  if (r.shipUnit === "盒") return Number(r.unitWeight) || 0;
  if (r.shipUnit === "袋") return Number(r.unitWeight) || 0;
  return packsPerCarton > 0 ? wCarton / packsPerCarton : wCarton;
}
export function cartonWeight(r) { return sortWeight(r); }
export function sortItemsByCartonWeight(items) {
  return (items || [])
    .map((r, i) => [r, i])
    .sort((a, b) => (cartonWeight(b[0]) - cartonWeight(a[0])) || (a[1] - b[1]))
    .map(([r]) => r);
}
export function sortPlanByCartonWeight(plan) {
  for (const p of plan?.pallets || []) p.items = sortItemsByCartonWeight(p.items);
  return plan;
}

// 排板分配（ExecutePalletLogic）
// params: {stdCubic=55, fullOverloadPct=5, looseOverloadPct=5}
export function planPallets(converted, params = {}) {
  const stdCubic = Number(params.stdCubic) || 55;
  const fullRate = 1 + (Number(params.fullOverloadPct ?? 5) / 100);
  const looseRate = 1 + (Number(params.looseOverloadPct ?? 5) / 100);
  const cap = stdCubic * looseRate;

  const ok = converted.filter((r) => r.status === "OK");
  const notFound = converted.filter((r) => r.status !== "OK");

  // 階段一：整板分離（同品號彙總，順序照首次出現）
  const byCode = new Map();
  for (const r of ok) {
    if (!byCode.has(r.code)) byCode.set(r.code, []);
    byCode.get(r.code).push(r);
  }
  const pallets = []; // {no, kind, items:[{...row, shipQty, origQty, remark}]}
  let palletNo = 1;
  const mixed = [];

  for (const [code, rows] of byCode) {
    const totalEq = rows.reduce((s, r) => s + r.eqCarton, 0);
    const std = rows[0].stdPerPallet > 0 ? rows[0].stdPerPallet : 999;
    if (totalEq >= std * 0.9) {
      let fullTotal = totalEq <= std * fullRate ? totalEq : Math.floor(totalEq / std) * std;
      let accu = 0;
      for (const r of rows) {
        let remEq = r.eqCarton;
        const ratioS = remEq ? r.shipQty / remEq : 0;
        const ratioO = remEq ? r.origQty / remEq : 0;
        while (remEq > 0.001) {
          if (fullTotal > 0.001) {
            let take = Math.min(remEq, fullTotal, std);
            // 分板後撿貨文字依該板實際包數重算，不沿用整單 pickText
            const segPacks = r.eqCarton > 0 ? (Number(r.totalPacks) || 0) * take / r.eqCarton : 0;
            const segPick = segmentPick(r, segPacks);
            pallets.push({
              no: palletNo, kind: "整板",
              items: [{ ...r, shipQty: Math.round(take * ratioS * 10) / 10, origQty: Math.round(take * ratioO * 10) / 10, pickText: segPick.text, pieces: segPick.pieces, remark: "整板" }],
            });
            remEq -= take; fullTotal -= take; accu += take;
            if (accu >= std * 0.99 || fullTotal <= 0) { palletNo++; accu = 0; }
          } else {
            const segPacks = r.eqCarton > 0 ? (Number(r.totalPacks) || 0) * remEq / r.eqCarton : 0;
            const segPick = segmentPick(r, segPacks);
            mixed.push({ ...r, shipQty: Math.round(remEq * ratioS * 10) / 10, origQty: Math.round(remEq * ratioO * 10) / 10, pickText: segPick.text, pieces: segPick.pieces });
            remEq = 0;
          }
        }
      }
    } else {
      mixed.push(...rows);
    }
  }
  // 整板同板號合併（同一板可能多列同品號）
  const merged = [];
  for (const p of pallets) {
    const last = merged[merged.length - 1];
    if (last && last.no === p.no && last.kind === "整板") last.items.push(...p.items);
    else merged.push(p);
  }

  // 階段二前：整板開放併入散品（先併板再開新板）。
  // 只有併入整板後能少開一板併板時才併，否則維持原分配，
  // 不拆品項、加入後不超過併板上限 cap、不造成其他品項多開板。
  let totalLoose = mixed.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
  let looseNeeded = totalLoose > 0 ? Math.ceil(totalLoose / cap) : 0;
  const fullPallets = merged.filter((p) => p.kind === "整板");
  if (fullPallets.length && looseNeeded > 0) {
    const cubicOfP = (p) => p.items.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
    const spares0 = fullPallets.map((p) => cap - cubicOfP(p));
    const maxSpare = Math.max(...spares0);
    // 併入量至少達 threshold，剩餘散品才裝得進 looseNeeded-1 板
    const threshold = totalLoose - (looseNeeded - 1) * cap;
    const candidates = mixed
      .filter((r) => r.shipQty * r.unitCubic <= maxSpare + 1e-9)
      .sort((a, b) => {
        const sa = seriesName(a.name) === "ZZZ_NONE" ? 0 : 1;
        const sb = seriesName(b.name) === "ZZZ_NONE" ? 0 : 1;
        return sa - sb || b.shipQty * b.unitCubic - a.shipQty * a.unitCubic;
      });
    const suffix = new Array(candidates.length + 1).fill(0);
    for (let i = candidates.length - 1; i >= 0; i--)
      suffix[i] = suffix[i + 1] + candidates[i].shipQty * candidates[i].unitCubic;
    let found = null, nodes = 0;
    const dfs = (i, spares, chosen, chosenCubic) => {
      if (found || ++nodes > 200000) return;
      if (chosenCubic >= threshold - 1e-9) { found = [...chosen]; return; }
      if (i >= candidates.length || chosenCubic + suffix[i] < threshold - 1e-9) return;
      const r = candidates[i], need = r.shipQty * r.unitCubic;
      const tried = new Set();
      for (let j = 0; j < spares.length; j++) {
        if (spares[j] < need - 1e-9 || tried.has(spares[j])) continue;
        tried.add(spares[j]);
        spares[j] -= need;
        chosen.push([r, fullPallets[j]]);
        dfs(i + 1, spares, chosen, chosenCubic + need);
        chosen.pop();
        spares[j] += need;
        if (found) return;
      }
      dfs(i + 1, spares, chosen, chosenCubic);
    };
    if (threshold > 0 && suffix[0] >= threshold - 1e-9) dfs(0, [...spares0], [], 0);
    if (found) {
      for (const [r, target] of found) {
        const s = seriesName(r.name);
        target.items.push({ ...r, remark: s === "ZZZ_NONE" ? "散貨混板" : `-${s}` });
        mixed.splice(mixed.indexOf(r), 1);
      }
      totalLoose = mixed.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
      looseNeeded = totalLoose > 0 ? Math.ceil(totalLoose / cap) : 0;
    }
  }

  // 階段二：併板板數

  if (looseNeeded > 0) {
    const sorted = [...mixed].sort((a, b) => (a.code < b.code ? -1 : a.code > b.code ? 1 : 0));
    const withSeries = sorted.map((r) => ({ ...r, series: seriesName(r.name) }));
    const stats = new Map();
    for (const r of withSeries) {
      if (!stats.has(r.series)) stats.set(r.series, 0);
      stats.set(r.series, stats.get(r.series) + r.shipQty * r.unitCubic);
    }
    const seriesList = [...stats.keys()]
      .filter((k) => k !== "ZZZ_NONE")
      .sort((a, b) => stats.get(b) - stats.get(a));

    const palletCubic = new Array(looseNeeded).fill(0);
    const loosePallets = Array.from({ length: looseNeeded }, (_, i) => ({
      no: palletNo + i, kind: "併板", items: [],
    }));
    let currentIdx = 0, lastPart = "", target = 0;

    for (const s of seriesList) {
      currentIdx = (currentIdx + 1) % looseNeeded;
      for (const r of withSeries.filter((x) => x.series === s)) {
        const itemCubic = r.shipQty * r.unitCubic;
        if (r.code !== lastPart) {
          if (palletCubic[currentIdx] + itemCubic > cap) {
            currentIdx = (currentIdx + 1) % looseNeeded;
          }
          target = currentIdx;
        }
        loosePallets[target].items.push({ ...r, remark: `-${s}` });
        palletCubic[target] += itemCubic;
        lastPart = r.code;
      }
    }

    for (const r of withSeries.filter((x) => x.series === "ZZZ_NONE")) {
      const need = r.shipQty * r.unitCubic;
      let targetP = -1;
      if (looseNeeded > 1) {
        for (let j = 0; j < looseNeeded; j++) {
          if (cap - palletCubic[j] >= need) {
            if (targetP === -1 || palletCubic[j] < palletCubic[targetP]) targetP = j;
          }
        }
        if (targetP === -1) {
          targetP = palletCubic.indexOf(Math.min(...palletCubic));
        }
      } else targetP = 0;
      loosePallets[targetP].items.push({ ...r, remark: "散貨混板" });
      palletCubic[targetP] += need;
    }
    merged.push(...loosePallets.filter((p) => p.items.length));
  }

  // 階段三：整板開放併入散品。散品先照原規則分配，再嘗試把一整板
  // 併板品項整批移入其他板（整板優先），加入後不超過併板上限 cap；
  // 成功才移動並少開一板，失敗維持原分配，不拆品項、不增加板數。
  const cubicOf = (p) => p.items.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
  let eliminated = true;
  while (eliminated) {
    eliminated = false;
    if (!merged.some((p) => p.kind === "整板")) break;
    const loosePallets = merged
      .filter((p) => p.kind !== "整板" && p.items.length)
      .sort((a, b) => cubicOf(a) - cubicOf(b));
    for (const lp of loosePallets) {
      const targets = merged.filter((p) => p !== lp);
      const items = [...lp.items].sort(
        (a, b) => b.shipQty * b.unitCubic - a.shipQty * a.unitCubic);
      // 兩種放法都試：整板優先、整體最佳配合；任一成功且有用整板即採用
      let plan = null;
      for (const preferFull of [true, false]) {
        const spare = new Map(targets.map((p) => [p, cap - cubicOf(p)]));
        const assign = [];
        let usedFull = false, ok = true;
        for (const r of items) {
          const need = r.shipQty * r.unitCubic;
          const fits = targets.filter((p) => spare.get(p) >= need - 1e-9);
          if (!fits.length) { ok = false; break; }
          const fullFits = fits.filter((p) => p.kind === "整板");
          const pool = preferFull && fullFits.length ? fullFits : fits;
          const target = pool.reduce((best, p) => (spare.get(p) < spare.get(best) ? p : best));
          assign.push([r, target]);
          spare.set(target, spare.get(target) - need);
          if (target.kind === "整板") usedFull = true;
        }
        if (ok && usedFull) { plan = assign; break; }
      }
      if (plan) {
        for (const [r, target] of plan) target.items.push(r);
        merged.splice(merged.indexOf(lp), 1);
        eliminated = true;
        break;
      }
    }
  }
  merged.forEach((p, i) => { p.no = i + 1; });

  for (const p of merged) {
    p.items = sortItemsByCartonWeight(p.items);
    p.cubic = p.items.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
    p.weight = p.items.reduce((s, r) => s + r.shipQty * r.unitWeight, 0);
    p.ratio = stdCubic ? p.cubic / stdCubic : 0;
  }
  merged.sort((a, b) => a.no - b.no);
  return { pallets: merged, notFound, totalLooseCubic: totalLoose, looseNeeded, cap, stdCubic };
}

// ── 第二期正式寫入 payload 組裝 ──────────────────────────────
// 欄位對應比照 Excel Upload_Buffer → mod_load 三表上傳：
// 一效期拆列一列品項、撿貨/訂單數量文字依該列包數換算、
// 棧板總重/材積取 1 位小數、裝載率百分比 1 位小數。
function round1(v) { return Math.round(Number(v || 0) * 10) / 10; }

export function cartonBarcode(barcode, packsPerCarton) {
  const code = String(barcode || "").trim();
  if (code.length < 12) return "商品條碼格式不符";
  const n = Math.round(Number(packsPerCarton) || 0);
  let prefix = "0";
  if ([3, 6, 8].includes(n)) prefix = "6";
  else if (n >= 10 && n <= 19) prefix = "1";
  else if (n >= 20 && n <= 29) prefix = "2";
  else if (n >= 30 && n <= 39) prefix = "3";
  else if (n >= 40 && n <= 49) prefix = "4";
  else if (n >= 50 && n <= 59) prefix = "5";
  else if (n >= 60) prefix = "7";
  const temp13 = prefix + code.slice(0, 12);
  let sum = 0;
  for (let i = 0; i < temp13.length; i++) {
    const digit = Number(temp13[i]) || 0;
    const fromRight = temp13.length - i; // 最右碼為第 1 位，乘 3
    sum += digit * (fromRight % 2 === 1 ? 3 : 1);
  }
  const check = (10 - (sum % 10)) % 10;
  return temp13 + String(check);
}

// 依該效期列包數 takePacks 換算撿貨文字與件數（Excel finalG/pieceValue）
function segmentPick(row, takePacks) {
  const pPerB = Number(row.packsPerCarton) || 0;
  if (row.shipUnit === "袋" || /^A/i.test(row.code)) {
    // A 原料以包/袋訂購時 1 包即 1 袋；以 KG 訂購才除以每袋公斤數。
    // 袋數無條件進位、至少 1 袋，與畫面 convertItem 一致（避免 1/25 變 0 袋）。
    const bagsRaw = (/^A/i.test(row.code) && row.originUnit !== "KG")
      ? takePacks
      : (pPerB > 0 ? takePacks / pPerB : takePacks);
    const bags = bagsRaw > 0 ? Math.max(1, Math.ceil(bagsRaw - 1e-9)) : 0;
    return { text: `${bags}袋`, pieces: bags };
  }
  const packsPerBox = Number(row.packsPerBox) || 0;
  if (packsPerBox > 0 && pPerB > 0) {
    const crates = Math.floor(takePacks / pPerB);
    const rem = takePacks - crates * pPerB;
    const boxes = Math.floor(rem / packsPerBox);
    const packs = Math.floor(rem - boxes * packsPerBox + 0.5);
    const parts = [];
    if (crates > 0) parts.push(`${crates}箱`);
    if (boxes > 0) parts.push(`${boxes}盒`);
    if (packs > 0) parts.push(`${packs}包`);
    return {
      text: parts.length ? parts.join("+") : "0盒",
      pieces: crates + boxes + (packs > 0 ? 1 : 0),
    };
  }
  if (pPerB > 0) {
    const crates = Math.floor(takePacks / pPerB);
    const loose = Math.round(takePacks - crates * pPerB);
    if (crates > 0 && loose > 0) return { text: `${crates}箱+${loose}${row.originUnit}`, pieces: crates + 1 };
    if (crates > 0) return { text: `${crates}箱`, pieces: crates };
    return { text: `${loose}${row.originUnit}`, pieces: 1 };
  }
  return { text: `${Math.round(takePacks)}${row.originUnit}`, pieces: Math.round(takePacks) };
}

function segmentOrderText(row, takePacks) {
  const pPerB = Number(row.packsPerCarton) || 0;
  if (row.originUnit === "箱" && pPerB > 0) return `${Math.round(takePacks / pPerB)}箱`;
  const packsPerBox = Number(row.packsPerBox) || 0;
  if (row.originUnit === "盒" && packsPerBox > 0) return `${Math.round(takePacks / packsPerBox)}盒`;
  return `${Math.round(takePacks)}${row.originUnit}`;
}

function expiryIso(expiry) {
  if (!expiry) return null;
  const d = expiry instanceof Date ? expiry : new Date(expiry);
  if (isNaN(d)) return null;
  const y = d.getFullYear(), m = String(d.getMonth() + 1).padStart(2, "0"), day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

// plan: planPallets 結果；lotRows: allocateLots 的 rows
export function buildWritePayload({ vendor, mmdd, shipDateIso, plan, lotRows }) {
  const lotQueues = new Map();
  for (const r of lotRows || []) {
    lotQueues.set(r.code + "|" + r.item, (r.lots || []).map((l) => ({ ...l, remaining: Number(l.qty) || 0 })));
  }
  const pallets = [];
  let totalPieces = 0;
  for (const p of plan.pallets) {
    const items = [];
    let serial = 1;
    for (const r of sortItemsByCartonWeight(p.items)) {
      const ratio = r.shipQtyFull > 0 ? r.shipQty / r.shipQtyFull : 1;
      let segmentPacks = (Number(r.totalPacks) || 0) * ratio;
      const queue = lotQueues.get(r.code + "|" + r.item) || [];
      while (segmentPacks > 0.01) {
        let expiry = null, warn = "", take;
        while (queue.length && queue[0].remaining <= 0.01) queue.shift();
        if (queue.length) {
          const lot = queue[0];
          take = Math.min(segmentPacks, lot.remaining);
          lot.remaining -= take;
          expiry = expiryIso(lot.expiry);
          warn = lot.warn || "";
        } else {
          take = segmentPacks;
        }
        segmentPacks -= take;
        const pick = segmentPick(r, take);
        items.push({
          line_no: String(serial++).padStart(3, "0"),
          item_no: r.code,
          item_name: r.name + (String(warn).includes("效期不足") ? " (效期不足)" : ""),
          unit_weight: Number(r.weightPerCarton ?? r.unitWeight) || 0,
          qty_target_text: pick.text,
          qty_order_text: segmentOrderText(r, take),
          exp_date: expiry,
          ori_date: expiry,
          qty_target_pcs: pick.pieces,
          barcode: r.barcode || "",
          b_code: cartonBarcode(r.barcode, r.packsPerCarton),
        });
      }
    }
    const palletPieces = items.reduce((s, i) => s + i.qty_target_pcs, 0);
    totalPieces += palletPieces;
    pallets.push({
      pallet_no: `棧板 #${p.no}`,
      total_weight: round1(p.weight),
      total_cubic: round1(p.cubic),
      space_ratio: Math.round((Number(p.ratio) || 0) * 1000) / 1000,
      total_pieces: palletPieces,
      items,
    });
  }
  return {
    order_no: `${vendor}_${mmdd}`,
    ship_vendor: vendor,
    ship_date: shipDateIso,
    total_weight: round1(pallets.reduce((s, p) => s + p.total_weight, 0)),
    total_cubic: round1(pallets.reduce((s, p) => s + p.total_cubic, 0)),
    total_pieces: totalPieces,
    total_pallets: pallets.length,
    pallets,
  };
}

// ── 第三期列印報表資料 ──────────────────────────────────────
// 效期顯示格式：只影響效期欄，列印日期固定 yyyy/mm/dd hh:mm。
export function formatExpiryDate(expiry, fmt = "mm/dd/yyyy") {
  if (!expiry) return "";
  const d = expiry instanceof Date ? expiry : new Date(expiry);
  if (isNaN(d)) return String(expiry);
  const y = d.getFullYear(), m = String(d.getMonth() + 1).padStart(2, "0"), day = String(d.getDate()).padStart(2, "0");
  return fmt === "yyyy/mm/dd" ? `${y}/${m}/${day}` : `${m}/${day}/${y}`;
}

export function formatPrintDate(now = new Date()) {
  const p = (n) => String(n).padStart(2, "0");
  return `${now.getFullYear()}/${p(now.getMonth() + 1)}/${p(now.getDate())} ${p(now.getHours())}:${p(now.getMinutes())}`;
}

// 依效期拆列組報表資料（棧板標籤/對點共用）：一效期一列，
// 撿貨/訂單數量文字與件數比照 Excel finalG/finalH/pieceValue。
export function buildReportData({ plan, lotRows, converted }) {
  const lotQueues = new Map();
  for (const r of lotRows || []) {
    lotQueues.set(r.code + "|" + r.item, (r.lots || []).map((l) => ({ ...l, remaining: Number(l.qty) || 0 })));
  }
  const pallets = plan.pallets.map((p) => {
    const segments = [];
    let serial = 1;
    const sortedItems = sortItemsByCartonWeight(p.items);
    for (const r of sortedItems) {
      const ratio = r.shipQtyFull > 0 ? r.shipQty / r.shipQtyFull : 1;
      let segmentPacks = (Number(r.totalPacks) || 0) * ratio;
      const queue = lotQueues.get(r.code + "|" + r.item) || [];
      while (segmentPacks > 0.01) {
        let expiry = null, warn = "", take;
        while (queue.length && queue[0].remaining <= 0.01) queue.shift();
        if (queue.length) {
          const lot = queue[0];
          take = Math.min(segmentPacks, lot.remaining);
          lot.remaining -= take;
          expiry = lot.expiry;
          warn = lot.warn || "";
        } else {
          take = segmentPacks;
        }
        segmentPacks -= take;
        const pick = segmentPick(r, take);
        segments.push({
          serial: serial++, item: r.item, code: r.code,
          name: r.name + (String(warn).includes("效期不足") ? " (效期不足)" : ""),
          expiry, warn, pickText: pick.text, pieces: pick.pieces,
          orderText: segmentOrderText(r, take),
          unitWeight: Number(r.weightPerCarton ?? r.unitWeight) || 0,
        });
      }
    }
    return {
      no: p.no, kind: p.kind, cubic: p.cubic, weight: p.weight, ratio: p.ratio,
      items: sortedItems, segments,
      pieces: segments.reduce((s, x) => s + x.pieces, 0),
    };
  });
  const palletOf = new Map();
  for (const p of plan.pallets) {
    for (const r of p.items) {
      const key = r.code + "|" + r.item;
      if (!palletOf.has(key)) palletOf.set(key, []);
      if (!palletOf.get(key).includes(p.no)) palletOf.get(key).push(p.no);
    }
  }
  return { pallets, palletOf, notFound: plan.notFound || [], cap: plan.cap };
}
