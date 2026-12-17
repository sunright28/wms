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
    pickText = `${Math.round(shipQty)}袋`;
    pieces = shipQty > 0 ? Math.ceil(shipQty) : 0;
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
    ...base, status: "OK", shipUnit, shipQty, eqCarton,
    totalCubic: eqCarton * cubicPerCarton, totalWeight: eqCarton * weightPerCarton,
    unitWeight, unitCubic, packsPerCarton, stdPerPallet, pickText, pieces, totalPacks,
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
  const d = t.indexOf("-");
  if (d > 0 && d <= 4) {
    const prefix = t.slice(0, d);
    if (!/\d/.test(prefix)) return prefix.includes("南") ? "南北坊" : prefix;
  }
  return "ZZZ_NONE";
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
            pallets.push({
              no: palletNo, kind: "整板",
              items: [{ ...r, shipQty: Math.round(take * ratioS * 10) / 10, origQty: Math.round(take * ratioO * 10) / 10, remark: "整板" }],
            });
            remEq -= take; fullTotal -= take; accu += take;
            if (accu >= std * 0.99 || fullTotal <= 0) { palletNo++; accu = 0; }
          } else {
            mixed.push({ ...r, shipQty: Math.round(remEq * ratioS * 10) / 10, origQty: Math.round(remEq * ratioO * 10) / 10 });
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

  // 階段二：併板板數
  const totalLoose = mixed.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
  const looseNeeded = totalLoose > 0 ? Math.ceil(totalLoose / cap) : 0;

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

  for (const p of merged) {
    p.cubic = p.items.reduce((s, r) => s + r.shipQty * r.unitCubic, 0);
    p.weight = p.items.reduce((s, r) => s + r.shipQty * r.unitWeight, 0);
    p.ratio = stdCubic ? p.cubic / stdCubic : 0;
  }
  merged.sort((a, b) => a.no - b.no);
  return { pallets: merged, notFound, totalLooseCubic: totalLoose, looseNeeded, cap };
}
