import React, { useEffect, useMemo, useState } from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";

const DEFAULT_PROCESS_TEMPLATE = [
  { id: "p1", name: "配件采购", department: "采购部", days: 3, remindHours: 48 },
  { id: "p2", name: "模具检查", department: "模具部", days: 1, remindHours: 24 },
  { id: "p3", name: "注塑生产", department: "注塑部", days: 3, remindHours: 12 },
  { id: "p4", name: "修边处理", department: "生产部", days: 1, remindHours: 12 },
  { id: "p5", name: "质量检验", department: "品控部", days: 1, remindHours: 8 },
  { id: "p6", name: "装配", department: "装配部", days: 2, remindHours: 24 },
  { id: "p7", name: "包装", department: "包装部", days: 1, remindHours: 24 },
  { id: "p8", name: "出货", department: "仓库", days: 1, remindHours: 48 },
];

const BASE_TABS = ["生产看板", "订单管理", "排产计划", "物料配件", "模具管理", "异常处理", "提醒中心", "环节设置"];
const ROLE_OPTIONS = ["viewer", "worker", "qc", "purchase", "warehouse", "manager", "admin"];
const ROLE_LABELS = {
  admin: "系统管理员",
  manager: "生产主管",
  warehouse: "仓库",
  purchase: "采购",
  qc: "质检",
  worker: "车间员工",
  viewer: "只读",
  editor: "生产主管",
};
const ROLE_DESCRIPTIONS = {
  admin: "所有权限，含用户管理、删除配件、备份和系统设置",
  manager: "订单、排产、异常、提醒和操作日志",
  warehouse: "物料入库、库存维护和提醒",
  purchase: "缺料、采购、到货登记和提醒",
  qc: "质检、排产工序、异常处理和提醒",
  worker: "员工端，只能查看和操作自己的工序任务",
  viewer: "只读查看，不能修改数据",
};
const ROLE_TABS = {
  admin: [...BASE_TABS, "操作日志", "用户管理"],
  manager: ["生产看板", "订单管理", "排产计划", "异常处理", "提醒中心", "操作日志"],
  warehouse: ["生产看板", "物料配件", "提醒中心"],
  purchase: ["生产看板", "物料配件", "提醒中心"],
  qc: ["生产看板", "排产计划", "异常处理", "提醒中心"],
  viewer: BASE_TABS,
  worker: [],
};
const ROLE_WRITE_TABS = {
  admin: new Set([...BASE_TABS, "用户管理", "操作日志"]),
  manager: new Set(["订单管理", "排产计划", "异常处理"]),
  warehouse: new Set(["物料配件"]),
  purchase: new Set(["物料配件"]),
  qc: new Set(["排产计划", "异常处理"]),
  worker: new Set(["员工端"]),
  viewer: new Set(),
};
const ORDER_PALETTE = [
  { color: "#2563eb", bg: "#dbeafe", soft: "#eff6ff" },
  { color: "#dc2626", bg: "#fee2e2", soft: "#fef2f2" },
  { color: "#059669", bg: "#d1fae5", soft: "#ecfdf5" },
  { color: "#ea580c", bg: "#ffedd5", soft: "#fff7ed" },
  { color: "#7c3aed", bg: "#ede9fe", soft: "#f5f3ff" },
  { color: "#0891b2", bg: "#cffafe", soft: "#ecfeff" },
  { color: "#db2777", bg: "#fce7f3", soft: "#fdf2f8" },
  { color: "#ca8a04", bg: "#fef3c7", soft: "#fffbeb" },
  { color: "#4f46e5", bg: "#e0e7ff", soft: "#eef2ff" },
  { color: "#16a34a", bg: "#dcfce7", soft: "#f0fdf4" },
  { color: "#9333ea", bg: "#f3e8ff", soft: "#faf5ff" },
  { color: "#0f766e", bg: "#ccfbf1", soft: "#f0fdfa" },
];

function uid() {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") return crypto.randomUUID();
  return `id-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}
function formatLocalDate(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}
function todayISO() { return formatLocalDate(new Date()); }
function dateFromISO(value) { return new Date(`${String(value || todayISO()).slice(0, 10)}T00:00:00`); }
function addDays(value, days) { const d = dateFromISO(value); d.setDate(d.getDate() + Number(days || 0)); return formatLocalDate(d); }
function diffDays(a, b) { return Math.ceil((dateFromISO(b).getTime() - dateFromISO(a).getTime()) / 86400000); }
function maxISODate(values) {
  return values.filter(Boolean).sort().at(-1) || todayISO();
}
function hashText(value) { return String(value || "").split("").reduce((sum, ch) => sum + ch.charCodeAt(0), 0); }
function orderTone(orderNo) {
  const match = String(orderNo || "").match(/(\d+)(?!.*\d)/);
  const index = match ? Math.max(0, Number(match[1]) - 1) : hashText(orderNo);
  if (index < ORDER_PALETTE.length) return ORDER_PALETTE[index];
  const hue = Math.round((index * 137.508) % 360);
  return {
    color: `hsl(${hue} 72% 42%)`,
    bg: `hsl(${hue} 86% 92%)`,
    soft: `hsl(${hue} 90% 97%)`,
  };
}
function dotStyle(orderNo) { return { backgroundColor: orderTone(orderNo).color }; }
function cardStyle(orderNo) { const tone = orderTone(orderNo); return { borderLeft: `10px solid ${tone.color}`, background: "#fff", boxShadow: "0 14px 34px rgba(15, 23, 42, 0.08)" }; }
function preOrderStyle() { return { borderLeft: "10px solid #8b5cf6", background: "#fff", boxShadow: "0 14px 34px rgba(15, 23, 42, 0.08)" }; }
function orderCardStyle(order) { return order?.status === "预增订单" ? preOrderStyle() : cardStyle(order.orderNo); }
function rowStyle(orderNo) { const tone = orderTone(orderNo); return { boxShadow: `inset 10px 0 0 ${tone.color}`, background: "#fff" }; }
function orderRowStyle(order) { return order?.status === "预增订单" ? { boxShadow: "inset 10px 0 0 #8b5cf6", background: "#fff" } : rowStyle(order.orderNo); }

function clonePlan(plan) {
  const source = Array.isArray(plan) && plan.length ? plan : DEFAULT_PROCESS_TEMPLATE;
  return source.map((item) => ({
    id: item.id || uid(),
    name: item.name ?? "",
    department: item.department ?? "",
    days: Math.max(1, Number(item.days || 1)),
    remindHours: Math.max(1, Number(item.remindHours || 24)),
  }));
}
function normalizePlan(plan) { return clonePlan(plan).filter((item) => String(item.name || "").trim()); }
function newProcess() { return { id: uid(), name: "", department: "", days: 1, remindHours: 24 }; }
function emptyDraft(template) {
  return { customer: "", intention: "", model: "", color: "", quantity: 1000, deliveryDate: todayISO(), priority: "普通", materialStatus: "齐套", moldStatus: "可用", materialRequirements: [], processPlan: clonePlan(template), orderType: "正式订单", followUpDate: addDays(todayISO(), 7), sourceNote: "", preOrderImages: [] };
}
function loadLocal(key, fallbackFactory) {
  const fallback = typeof fallbackFactory === "function" ? fallbackFactory() : fallbackFactory;
  try {
    if (typeof window === "undefined") return fallback;
    const raw = window.localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch {
    return fallback;
  }
}
function saveLocal(key, value) {
  try {
    if (typeof window !== "undefined") window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // ignore storage errors
  }
}
async function loadServerState() {
  const response = await fetch("/api/state", { cache: "no-store" });
  if (!response.ok) throw new Error("无法读取本地数据库");
  const payload = await response.json();
  return payload.state || {};
}
async function saveServerState(state) {
  const response = await fetch("/api/state", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({ state }),
  });
  if (!response.ok) throw new Error("无法写入本地数据库");
}
async function apiJson(path, options = {}) {
  const response = await fetch(path, {
    ...options,
    headers: { "content-type": "application/json", ...(options.headers || {}) },
  });
  const payload = await response.json().catch(() => ({}));
  if (!response.ok || payload.ok === false) throw new Error(payload.error || "请求失败");
  return payload;
}
function writeOperationLog(log) {
  return apiJson("/api/logs", { method: "POST", body: JSON.stringify(log) }).catch((error) => {
    console.warn("操作日志写入失败：", error);
  });
}
function roleLabel(role) {
  return ROLE_LABELS[role] || role || "未知角色";
}

function defaultOrders() {
  return [];
}
function defaultMaterials() {
  return [];
}
function defaultInventoryLogs() {
  return [];
}
function defaultExceptions() {
  return [];
}
function ensureSampleExceptions(list) {
  return Array.isArray(list) ? list : [];
}
function defaultMolds() {
  return [];
}
const PINYIN_MAP = {
  宏: "hong", 红: "hong", 河: "he", 昌: "chang", 华: "hua", 海: "hai", 恒: "heng", 航: "hang", 辉: "hui", 鸿: "hong",
  广: "guang", 光: "guang", 高: "gao", 国: "guo", 冠: "guan", 港: "gang", 共: "gong",
  德: "de", 达: "da", 东: "dong", 大: "da", 鼎: "ding",
  明: "ming", 美: "mei", 民: "min", 米: "mi",
  新: "xin", 兴: "xing", 信: "xin", 鑫: "xin", 星: "xing",
  正: "zheng", 中: "zhong", 志: "zhi", 智: "zhi", 众: "zhong",
  金: "jin", 佳: "jia", 嘉: "jia", 精: "jing", 景: "jing", 杰: "jie",
  瑞: "rui", 荣: "rong", 睿: "rui", 仁: "ren",
  天: "tian", 泰: "tai", 通: "tong", 腾: "teng",
  万: "wan", 威: "wei", 伟: "wei", 旺: "wang",
  永: "yong", 远: "yuan", 源: "yuan", 优: "you", 宇: "yu",
  利: "li", 联: "lian", 隆: "long", 龙: "long", 力: "li",
  宝: "bao", 百: "bai", 博: "bo", 邦: "bang",
  富: "fu", 福: "fu", 丰: "feng", 方: "fang",
  安: "an", 奥: "ao", 爱: "ai",
  凯: "kai", 康: "kang", 科: "ke", 克: "ke",
  普: "pu", 品: "pin", 鹏: "peng",
  森: "sen", 三: "san", 顺: "shun", 盛: "sheng", 圣: "sheng",
  诚: "cheng", 成: "cheng", 创: "chuang", 长: "chang", 超: "chao",
};
function pinyinText(value) {
  return String(value || "").split("").map((ch) => PINYIN_MAP[ch] || (/^[A-Za-z0-9]$/.test(ch) ? ch.toLowerCase() : "")).join("");
}
function pinyinInitials(value) {
  return String(value || "").split("").map((ch) => {
    const py = PINYIN_MAP[ch];
    if (py) return py[0];
    return /^[A-Za-z0-9]$/.test(ch) ? ch.toLowerCase() : "";
  }).join("");
}
function searchableText(...values) {
  const source = values.flat(Infinity).filter((value) => value !== undefined && value !== null).join(" ");
  return `${source} ${pinyinText(source)} ${pinyinInitials(source)}`.toLowerCase();
}
function matchesQuery(values, query) {
  const q = String(query || "").trim().toLowerCase();
  if (!q) return true;
  return searchableText(values).includes(q);
}
function rankBrandSuggestion(brand, input) {
  const q = String(input || "").trim().toLowerCase();
  if (!q) return 10;
  const lower = brand.toLowerCase();
  const full = pinyinText(brand);
  const initials = pinyinInitials(brand);
  if (lower.startsWith(q)) return 0;
  if (String(brand).startsWith(input)) return 0;
  if (full.startsWith(q)) return 1;
  if (initials.startsWith(q)) return 1;
  if (lower.includes(q) || full.includes(q) || initials.includes(q)) return 3;
  return 99;
}
function normalizeMold(item) {
  const relations = Array.isArray(item.relations) && item.relations.length
    ? item.relations
    : [{ id: uid(), factoryModel: item.factoryModel || item.internalModel || "", brand: item.brand || item.customerBrand || "", orderModel: item.orderModel || item.model || "" }];
  const normalizedRelations = relations.map((rel) => ({
    id: rel.id || uid(),
    factoryModel: rel.factoryModel || rel.internalModel || item.factoryModel || item.internalModel || "",
    brand: rel.brand || "",
    orderModel: rel.orderModel || rel.model || "",
  })).filter((rel) => rel.factoryModel || rel.brand || rel.orderModel);
  const firstRelation = normalizedRelations[0] || { factoryModel: "", brand: "", orderModel: "" };
  return {
    id: item.id || uid(),
    moldNo: item.moldNo || "未编号模具",
    factoryModel: firstRelation.factoryModel,
    moldFactory: item.moldFactory || item.toolingFactory || "",
    brand: firstRelation.brand,
    orderModel: firstRelation.orderModel,
    model: firstRelation.orderModel,
    relations: normalizedRelations.length ? normalizedRelations : [{ id: uid(), factoryModel: "", brand: "", orderModel: "" }],
    status: item.status || "可用",
    location: item.location || "未分配位置",
    repairDue: item.repairDue || "",
  };
}
function normalizeMolds(list) {
  return (Array.isArray(list) ? list : defaultMolds()).map(normalizeMold);
}
function moldDisplay(item) {
  const mold = normalizeMold(item);
  return `${mold.moldFactory || "-"} / ${mold.relations.map((rel) => `${rel.factoryModel || "-"} ${rel.brand || "-"} ${rel.orderModel || "-"}`).join("、")}`;
}
function newMold() {
  return { id: uid(), moldNo: "", moldFactory: "", relations: [{ id: uid(), factoryModel: "", brand: "", orderModel: "" }], status: "可用", location: "", repairDue: "" };
}

function normalizeMaterial(item) {
  const name = item.name || item.category || "未命名配件";
  const spec = item.spec || item.model || item.color || "通用规格";
  const stock = Number(item.stock || 0);
  const reserved = Number(item.reserved || 0);
  const safety = Number(item.safety || 0);
  const purchaseDays = Math.max(1, Number(item.purchaseDays || item.leadDays || item.deliveryDays || 3));
  const available = stock - reserved;
  const status = item.status || (available < 0 ? "缺料" : available < safety ? "低库存" : "齐套");
  return {
    id: item.id || uid(),
    sku: item.sku || `${hashText(`${name}-${spec}`)}-${name}`.toUpperCase(),
    category: item.category || name,
    name,
    spec,
    unit: item.unit || "个",
    stock,
    reserved,
    safety,
    purchaseDays,
    supplier: item.supplier || "未填写",
    location: item.location || "未分配库位",
    expectedArrival: item.expectedArrival || "",
    status,
  };
}
function normalizeMaterials(list) {
  return (Array.isArray(list) ? list : defaultMaterials()).map(normalizeMaterial);
}
function materialAvailable(item) { return Number(item.stock || 0) - Number(item.reserved || 0); }
function materialShortage(item) { return Math.max(0, Number(item.safety || 0) - materialAvailable(item)); }
function materialLabel(item) { return `${item.name} · ${item.spec}（${item.sku}）`; }
function materialStatus(item) {
  if (materialAvailable(item) < 0) return "缺料";
  if (materialAvailable(item) < Number(item.safety || 0)) return "低库存";
  return item.status === "停用" ? "停用" : "齐套";
}
function cleanHeader(value) { return String(value || "").trim().replace(/[\s_：:（）()\-\/\\]/g, "").toLowerCase(); }
function compactText(value) { return String(value ?? "").trim(); }
function readAlias(row, aliases) {
  const entries = Object.entries(row || {});
  const wanted = aliases.map(cleanHeader);
  const hit = entries.find(([key]) => wanted.includes(cleanHeader(key)));
  return hit ? compactText(hit[1]) : "";
}
function hasAlias(row, aliases) {
  const wanted = aliases.map(cleanHeader);
  return Object.keys(row || {}).some((key) => wanted.includes(cleanHeader(key)));
}
function readNumberAlias(row, aliases, fallback = 0) {
  const value = readAlias(row, aliases);
  if (value === "") return fallback;
  const numeric = Number(String(value).replace(/,/g, ""));
  return Number.isFinite(numeric) ? numeric : fallback;
}
function exportExcelFile(fileName, sheets) {
  const workbook = XLSX.utils.book_new();
  sheets.forEach((sheet) => {
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(sheet.rows), sheet.name);
  });
  XLSX.writeFile(workbook, fileName);
}
const MATERIAL_IMPORT_COLUMNS = [
  "SKU编码", "配件类别", "配件名称", "规格型号", "单位", "库存", "预占", "安全库存", "到货周期", "供应商", "库位", "预计到货", "状态",
];
const MOLD_IMPORT_COLUMNS = [
  "模具编号", "模具厂", "状态", "位置", "维修期限", "本厂型号", "品牌", "客户型号",
];
const EXCEL_IMPORT_MAX_BYTES = 5 * 1024 * 1024;
const EXCEL_IMPORT_MAX_ROWS = 2000;
const EXCEL_IMPORT_EXTENSIONS = [".xlsx", ".xls", ".csv"];
function emptyRow(columns) { return Object.fromEntries(columns.map((column) => [column, ""])); }
function exportMaterialTemplate() {
  exportExcelFile("配件导入模板.xlsx", [
    { name: "说明", rows: [
      { 说明: "在“配件导入”工作表填写数据后，可从系统的物料配件页面导入。" },
      { 说明: "SKU编码相同会更新原配件；SKU不存在会新增配件；空列不会覆盖系统已有字段。" },
      { 说明: "可识别别名：SKU、编码、名称、规格、库存、安全库存、采购周期、预计到货日等。" },
    ] },
    { name: "配件导入", rows: [{ ...emptyRow(MATERIAL_IMPORT_COLUMNS), SKU编码: "TIP-SIL-BK", 配件类别: "脚套", 配件名称: "脚套", 规格型号: "硅胶 黑色 通用款", 单位: "个", 库存: 3000, 预占: 0, 安全库存: 1000, 到货周期: 7, 供应商: "B供应商", 库位: "配件B架", 预计到货: "2026-05-03", 状态: "已下单" }] },
  ]);
}
function exportMoldTemplate() {
  exportExcelFile("模具导入模板.xlsx", [
    { name: "说明", rows: [
      { 说明: "在“模具导入”工作表填写数据后，可从系统的模具管理页面导入。" },
      { 说明: "同一模具编号的多行会自动合并成一个模具，并形成多条本厂型号/品牌/客户型号关系。" },
      { 说明: "已有模具编号会更新基础信息并追加不重复的型号关系。" },
    ] },
    { name: "模具导入", rows: [{ ...emptyRow(MOLD_IMPORT_COLUMNS), 模具编号: "MJ-058", 模具厂: "本厂模具房", 状态: "可用", 位置: "模具仓A区", 维修期限: "", 本厂型号: "F-MK-2026", 品牌: "A客户", 客户型号: "MK-2026" }] },
  ]);
}
async function readExcelRows(file) {
  const lowerName = String(file?.name || "").toLowerCase();
  const hasAllowedExtension = EXCEL_IMPORT_EXTENSIONS.some((ext) => lowerName.endsWith(ext));
  if (!hasAllowedExtension) throw new Error("仅支持 .xlsx / .xls / .csv 文件");
  if (file.size > EXCEL_IMPORT_MAX_BYTES) throw new Error("文件不能超过 5MB");
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) return [];
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "", raw: false });
  const filtered = rows.filter((row) => Object.values(row).some((value) => compactText(value)));
  if (filtered.length > EXCEL_IMPORT_MAX_ROWS) throw new Error(`单次最多导入 ${EXCEL_IMPORT_MAX_ROWS} 行`);
  return filtered;
}
function excelDateText(value) {
  const text = compactText(value);
  if (!text) return "";
  const date = new Date(text);
  if (!Number.isNaN(date.getTime()) && /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(text)) return formatLocalDate(date);
  return text.replace(/\//g, "-");
}
function parseMaterialRows(rows) {
  return rows.map((row, index) => {
    const aliases = {
      sku: ["SKU编码", "SKU", "编码", "物料编码", "配件编码"],
      category: ["配件类别", "类别", "分类"],
      name: ["配件名称", "名称", "物料名称", "品名"],
      spec: ["规格型号", "规格", "型号", "规格/型号", "配件规格"],
      unit: ["单位", "计量单位"],
      stock: ["现存", "库存", "初始库存", "库存数量", "数量"],
      reserved: ["预占", "已预占", "占用库存"],
      safety: ["安全库存", "最低库存", "警戒库存"],
      purchaseDays: ["到货周期", "默认到货周期", "采购周期", "交期天数", "到货周期天"],
      supplier: ["供应商", "厂家", "供货商"],
      location: ["库位", "位置", "仓位"],
      expectedArrival: ["预计到货", "预计到货日", "到货日期"],
      status: ["状态", "库存状态"],
    };
    const item = normalizeMaterial({
      id: uid(),
      sku: readAlias(row, aliases.sku),
      category: readAlias(row, aliases.category),
      name: readAlias(row, aliases.name),
      spec: readAlias(row, aliases.spec),
      unit: readAlias(row, aliases.unit) || "个",
      stock: readNumberAlias(row, aliases.stock, 0),
      reserved: readNumberAlias(row, aliases.reserved, 0),
      safety: readNumberAlias(row, aliases.safety, 0),
      purchaseDays: readNumberAlias(row, aliases.purchaseDays, 3),
      supplier: readAlias(row, aliases.supplier),
      location: readAlias(row, aliases.location),
      expectedArrival: excelDateText(readAlias(row, aliases.expectedArrival)),
      status: readAlias(row, aliases.status),
      importRow: index + 2,
    });
    item.importFields = Object.fromEntries(Object.entries(aliases).map(([key, list]) => [key, hasAlias(row, list)]));
    return item;
  }).filter((item) => item.sku || item.name || item.spec);
}
function mergeMaterials(existing, imported) {
  const current = (Array.isArray(existing) ? existing : []).map(normalizeMaterial);
  const bySku = new Map(current.map((item) => [cleanHeader(item.sku), item]));
  let added = 0;
  let updated = 0;
  const next = [...current];
  imported.forEach((item) => {
    const key = cleanHeader(item.sku);
    const found = key ? bySku.get(key) : null;
    if (found) {
      const index = next.findIndex((x) => x.id === found.id);
      const patch = Object.fromEntries(Object.entries(item).filter(([field]) => item.importFields?.[field]));
      next[index] = normalizeMaterial({ ...found, ...patch, id: found.id });
      updated += 1;
    } else {
      next.unshift(normalizeMaterial({ ...item, id: uid(), sku: item.sku || `${hashText(`${item.name}-${item.spec}`)}-${item.name}`.toUpperCase() }));
      added += 1;
    }
  });
  return { items: next, added, updated };
}
function parseMoldRows(rows) {
  const grouped = new Map();
  rows.forEach((row, index) => {
    const moldNo = readAlias(row, ["模具编号", "模具号", "模号", "编号"]);
    const relation = {
      id: uid(),
      factoryModel: readAlias(row, ["本厂型号", "内部型号", "工厂型号", "厂内型号"]),
      brand: readAlias(row, ["客户", "品牌", "客户品牌", "订单客户", "订单品牌"]),
      orderModel: readAlias(row, ["客户型号", "订单客户型号", "订单型号", "品牌型号", "产品型号", "型号"]),
    };
    if (!moldNo && !relation.factoryModel && !relation.brand && !relation.orderModel) return;
    const key = moldNo || `IMPORT-${index + 2}`;
    const current = grouped.get(key) || {
      id: uid(),
      moldNo: moldNo || key,
      moldFactory: readAlias(row, ["模具厂", "模具厂家", "开模厂", "供应商"]),
      status: readAlias(row, ["状态", "模具状态"]) || "可用",
      location: readAlias(row, ["位置", "库位", "存放位置"]),
      repairDue: excelDateText(readAlias(row, ["维修期限", "预计修复", "维修到期", "修复日期"])),
      relations: [],
    };
    current.moldFactory ||= readAlias(row, ["模具厂", "模具厂家", "开模厂", "供应商"]);
    current.location ||= readAlias(row, ["位置", "库位", "存放位置"]);
    current.repairDue ||= excelDateText(readAlias(row, ["维修期限", "预计修复", "维修到期", "修复日期"]));
    if (relation.factoryModel || relation.brand || relation.orderModel) current.relations.push(relation);
    grouped.set(key, current);
  });
  return [...grouped.values()].map(normalizeMold);
}
function mergeMolds(existing, imported) {
  const current = (Array.isArray(existing) ? existing : []).map(normalizeMold);
  const byNo = new Map(current.map((item) => [cleanHeader(item.moldNo), item]));
  let added = 0;
  let updated = 0;
  const next = [...current];
  imported.forEach((item) => {
    const found = byNo.get(cleanHeader(item.moldNo));
    if (found) {
      const relationKeys = new Set(found.relations.map((rel) => cleanHeader(`${rel.factoryModel}|${rel.brand}|${rel.orderModel}`)));
      const relations = [
        ...found.relations,
        ...item.relations.filter((rel) => {
          const key = cleanHeader(`${rel.factoryModel}|${rel.brand}|${rel.orderModel}`);
          if (relationKeys.has(key)) return false;
          relationKeys.add(key);
          return true;
        }),
      ];
      const index = next.findIndex((x) => x.id === found.id);
      next[index] = normalizeMold({ ...found, ...item, id: found.id, relations });
      updated += 1;
    } else {
      next.unshift(normalizeMold({ ...item, id: uid() }));
      added += 1;
    }
  });
  return { items: next, added, updated };
}
function normalizeRequirements(requirements) {
  return (Array.isArray(requirements) ? requirements : []).filter((item) => item.materialId && Number(item.quantity || 0) > 0).map((item) => ({
    ...item,
    quantity: Number(item.quantity || 0),
    purchaseDays: Math.max(1, Number(item.purchaseDays || item.leadDays || item.deliveryDays || 3)),
  }));
}
function summarizeMaterialStatus(requirements, materials) {
  const materialMap = Object.fromEntries(materials.map((item) => [item.id, item]));
  const shortages = normalizeRequirements(requirements).filter((req) => {
    const material = materialMap[req.materialId];
    return !material || materialAvailable(material) < Number(req.quantity || 0);
  });
  if (!shortages.length) return "齐套";
  return `缺${shortages.map((req) => req.name || materialMap[req.materialId]?.name || "配件").join("、")}`;
}

function buildTasks(order, fallbackTemplate = DEFAULT_PROCESS_TEMPLATE) {
  if (order.status === "预增订单") return [];
  let cursor = order.createdAt || todayISO();
  const plan = normalizePlan(order.processPlan && order.processPlan.length ? order.processPlan : fallbackTemplate);
  const overrides = order.taskOverrides || {};
  const requirements = normalizeRequirements(order.materialRequirements);
  const tasks = [];
  function createTask(step, index, start, end, suffix = step.id, legacyId = `${order.id}-${index}`) {
    const id = `${order.id}-${suffix}`;
    const override = overrides[id] || overrides[legacyId] || {};
    let status = override.status || "未开始";
    if (order.status === "已出货") status = "已完成";
    return { id, orderId: order.id, orderNo: order.orderNo, name: step.name, department: step.department, plannedStart: start, plannedEnd: end, actualStart: override.actualStart || "", actualEnd: override.actualEnd || "", exceptionNote: override.exceptionNote || "", status, remindHours: step.remindHours };
  }
  plan.forEach((step, index) => {
    const start = index === 0 ? cursor : addDays(cursor, 1);
    if (step.name === "配件采购" && requirements.length) {
      const materialTasks = requirements.map((req, reqIndex) => {
        const days = Math.max(1, Number(req.purchaseDays || step.days || 1));
        const end = addDays(start, days - 1);
        const name = `${req.name || "配件"}采购${req.spec ? ` · ${req.spec}` : ""}`;
        return createTask({ ...step, name, days }, index, start, end, `mat-${req.id || `${req.materialId}-${reqIndex}`}`, `${order.id}-${index}`);
      });
      tasks.push(...materialTasks);
      cursor = maxISODate(materialTasks.map((task) => task.plannedEnd));
      return;
    }
    const end = addDays(start, step.days - 1);
    tasks.push(createTask(step, index, start, end));
    cursor = end;
  });
  return tasks;
}
function estimateDelay(order, tasks) {
  if (order.status === "预增订单") return { plannedFinish: order.followUpDate || order.deliveryDate, estimatedDelivery: order.deliveryDate, delayDays: 0, reasons: [`预增订单，提醒日期：${order.followUpDate || "未设置"}`] };
  const plannedFinish = tasks[tasks.length - 1]?.plannedEnd || order.deliveryDate;
  let estimate = plannedFinish;
  const reasons = [];
  tasks.forEach((task) => {
    if (task.status !== "已完成") {
      const overdue = Math.max(0, diffDays(task.plannedEnd, todayISO()));
      if (overdue > 0) {
        estimate = addDays(estimate, overdue);
        reasons.push(`${task.name}已超期${overdue}天`);
      }
    }
  });
  if (order.materialStatus !== "齐套") { estimate = addDays(estimate, 2); reasons.push(`物料${order.materialStatus}，预估增加2天`); }
  if (order.moldStatus === "维修中") { estimate = addDays(estimate, 3); reasons.push("模具维修中，预估增加3天"); }
  if (order.moldStatus === "损坏") { estimate = addDays(estimate, 5); reasons.push("模具损坏，预估增加5天"); }
  if (order.moldStatus === "待检查") { estimate = addDays(estimate, 1); reasons.push("模具待检查，预估增加1天"); }
  if (order.status === "异常暂停") { estimate = addDays(estimate, 2); reasons.push("异常暂停，预估增加2天"); }
  const delayDays = Math.max(0, diffDays(order.deliveryDate, estimate));
  return { plannedFinish, estimatedDelivery: delayDays > 0 ? estimate : order.deliveryDate, delayDays, reasons };
}
function getRisk(order, tasks) {
  if (["已出货", "作废"].includes(order.status)) return "正常";
  if (order.status === "预增订单") return "预增";
  const delay = estimateDelay(order, tasks);
  const last = tasks[tasks.length - 1];
  const finishGap = last ? diffDays(last.plannedEnd, order.deliveryDate) : 0;
  const daysLeft = diffDays(todayISO(), order.deliveryDate);
  if (delay.delayDays > 0 || daysLeft < 0 || finishGap < 0 || order.status === "异常暂停") return "高风险";
  if (order.currentIssue || order.materialStatus !== "齐套" || order.moldStatus !== "可用" || daysLeft <= 5 || finishGap <= 2) return "中风险";
  return "正常";
}
function isArchivedOrder(order) {
  if (!["已出货", "作废"].includes(order.status)) return false;
  const baseDate = order.shippedAt || order.canceledAt || order.deliveryDate || order.createdAt;
  return diffDays(baseDate, todayISO()) > 30;
}
function isArchivedException(item) {
  if (item.status !== "已解决") return false;
  return diffDays(item.resolvedAt || item.createdAt, todayISO()) > 30;
}
function sortExceptions(list) {
  const rank = { 待处理: 0, 处理中: 1, 已解决: 2 };
  return [...list].sort((a, b) => {
    const statusGap = (rank[a.status] ?? 3) - (rank[b.status] ?? 3);
    if (statusGap) return statusGap;
    return dateFromISO(b.createdAt).getTime() - dateFromISO(a.createdAt).getTime();
  });
}
function badgeClass(type, value) {
  if (value === "预增" || value === "预增订单") return "bg-violet-100 text-violet-700 border-violet-200";
  if (type === "risk") return value === "高风险" ? "bg-red-100 text-red-700 border-red-200" : value === "中风险" ? "bg-amber-100 text-amber-700 border-amber-200" : "bg-emerald-100 text-emerald-700 border-emerald-200";
  if (type === "delay") return value >= 3 ? "bg-red-100 text-red-700 border-red-200" : value > 0 ? "bg-amber-100 text-amber-700 border-amber-200" : "bg-emerald-100 text-emerald-700 border-emerald-200";
  if (["异常", "异常暂停", "损坏", "已超期", "缺料", "作废"].includes(value)) return "bg-red-100 text-red-700 border-red-200";
  if (["进行中", "处理中", "暂停", "未到货", "维修中", "待检查", "已下单", "待排产", "低库存"].includes(value)) return "bg-amber-100 text-amber-700 border-amber-200";
  if (["已完成", "已解决", "齐套", "可用", "已出货"].includes(value)) return "bg-emerald-100 text-emerald-700 border-emerald-200";
  return "bg-slate-100 text-slate-700 border-slate-200";
}
function buildReminders(orders, materials, molds) {
  const list = [];
  orders.forEach((order) => {
    if (order.status === "预增订单") {
      const overdue = order.followUpDate && diffDays(order.followUpDate, todayISO()) > 0;
      list.push({ id: `pre-${order.id}`, level: overdue ? "高风险" : "预增", title: `${order.orderNo} 预增订单待确认`, desc: `${order.customer || "未填写客户"} · ${order.intention || order.model || "意向单"}，提醒日期：${order.followUpDate || "未设置"}${order.sourceNote ? `；备注：${order.sourceNote}` : ""}`, owner: "业务 / 生产主管" });
      return;
    }
    if (order.risk !== "正常") {
      const delayText = order.delay.delayDays ? `；预计延期${order.delay.delayDays}天，推算交货：${order.delay.estimatedDelivery}` : "";
      list.push({ id: `risk-${order.id}`, level: order.risk, title: `${order.orderNo} 存在交期风险`, desc: `${order.currentIssue || `物料：${order.materialStatus}，模具：${order.moldStatus}`}${delayText}`, owner: "生产主管 / 业务员" });
    }
    order.tasks.forEach((task) => {
      const daysLeft = diffDays(todayISO(), task.plannedEnd);
      if (task.status !== "已完成" && daysLeft < 0) list.push({ id: `late-${task.id}`, level: "高风险", title: `${task.name} 已超期`, desc: `${order.orderNo} 原计划 ${task.plannedEnd} 完成`, owner: task.department });
      else if (task.status !== "已完成" && daysLeft <= 1) list.push({ id: `soon-${task.id}`, level: "中风险", title: `${task.name} 快到期`, desc: `${order.orderNo} 需在 ${task.plannedEnd} 前完成`, owner: task.department });
    });
  });
  materials.forEach((item) => {
    const available = materialAvailable(item);
    if (materialStatus(item) !== "齐套" || available < Number(item.safety || 0)) list.push({ id: `mat-${item.id}`, level: available < 0 ? "高风险" : "中风险", title: `${item.name} ${item.spec} 库存或到货异常`, desc: `现存 ${item.stock}${item.unit}，预占 ${item.reserved}${item.unit}，可用 ${available}${item.unit}，安全库存 ${item.safety}${item.unit}，预计到货 ${item.expectedArrival || "未填写"}`, owner: "采购部" });
  });
  molds.forEach((item) => {
    const mold = normalizeMold(item);
    if (mold.status !== "可用") list.push({ id: `mold-${mold.id}`, level: "高风险", title: `${mold.moldNo} 模具不可用`, desc: `${moldDisplay(mold)} 当前状态：${mold.status}，维修期限：${mold.repairDue || "未填写"}`, owner: "模具部" });
  });
  return list;
}

function runSelfTests() {
  try {
    const sample = { id: "test-order", orderNo: "TEST-001", customer: "测试客户", model: "T-001", color: "黑色", quantity: 100, deliveryDate: "2099-01-20", priority: "普通", status: "生产中", materialStatus: "齐套", moldStatus: "可用", currentIssue: "", createdAt: "2099-01-01", processPlan: clonePlan(DEFAULT_PROCESS_TEMPLATE), taskOverrides: {} };
    const tasks = buildTasks(sample);
    console.assert(tasks.length === DEFAULT_PROCESS_TEMPLATE.length, "自检失败：应生成全部工序");
    console.assert(tasks[0].plannedEnd === "2099-01-03", "自检失败：工序天数计算错误");
    console.assert(buildTasks({ ...sample, processPlan: [{ id: "x", name: "只做质检", department: "品控部", days: 2, remindHours: 6 }] }).length === 1, "自检失败：应支持自定义流程");
    console.assert(buildTasks({ ...sample, materialRequirements: [{ id: "m1", materialId: "a", name: "脚套", spec: "黑色", quantity: 10, purchaseDays: 7 }, { id: "m2", materialId: "b", name: "鼻托", spec: "12mm", quantity: 10, purchaseDays: 3 }] }).filter((item) => item.name.includes("采购")).length === 2, "自检失败：配件采购应按配件拆分");
    console.assert(buildTasks({ ...sample, materialRequirements: [{ id: "m1", materialId: "a", name: "脚套", quantity: 10, purchaseDays: 7 }] })[0].plannedEnd === "2099-01-07", "自检失败：配件到货周期应影响采购任务");
    console.assert(buildTasks({ ...sample, status: "预增订单" }).length === 0, "自检失败：预增订单不应进入正式排产");
    console.assert(getRisk({ ...sample, status: "预增订单" }, []) === "预增", "自检失败：预增订单应有独立标记");
    console.assert(buildTasks({ ...sample, taskOverrides: { "test-order-p3": { status: "已完成" } } })[2].status === "已完成", "自检失败：工序状态应可覆盖");
    console.assert(buildTasks({ ...sample, taskOverrides: { "test-order-2": { status: "已完成" } } })[2].status === "已完成", "自检失败：应兼容旧版工序状态覆盖");
    console.assert(getRisk({ ...sample, status: "异常暂停" }, tasks) === "高风险", "自检失败：异常暂停应为高风险");
    console.assert(estimateDelay({ ...sample, deliveryDate: "2099-01-05", materialStatus: "缺脚套" }, tasks).delayDays > 0, "自检失败：缺料应推算延期");
    console.assert(cardStyle("TEST-001").borderLeft.includes("10px"), "自检失败：订单颜色应生成");
    console.assert(normalizePlan([{ name: "测试环节", department: "测试部", days: 0, remindHours: 0 }])[0].days === 1, "自检失败：流程天数最少1天");
    console.assert(typeof Empty === "function" && typeof MiniInput === "function", "自检失败：基础组件应存在");
  } catch (error) {
    console.error("自检执行失败：", error);
  }
}
if (import.meta.env?.DEV) runSelfTests();

export default function GlassesFactoryMVP() {
  const [currentUser, setCurrentUser] = useState(null);
  const [authChecked, setAuthChecked] = useState(false);
  const [setupRequired, setSetupRequired] = useState(false);
  const [orders, setOrders] = useState(() => loadLocal("gf_orders", defaultOrders));
  const [materials, setMaterials] = useState(() => normalizeMaterials(loadLocal("gf_materials", defaultMaterials)));
  const [molds, setMolds] = useState(() => normalizeMolds(loadLocal("gf_molds", defaultMolds)));
  const [templates, setTemplates] = useState(() => loadLocal("gf_templates", () => clonePlan(DEFAULT_PROCESS_TEMPLATE)));
  const [exceptions, setExceptions] = useState(() => ensureSampleExceptions(loadLocal("gf_exceptions", defaultExceptions)));
  const [inventoryLogs, setInventoryLogs] = useState(() => loadLocal("gf_inventory_logs", defaultInventoryLogs));
  const [storageReady, setStorageReady] = useState(false);
  const [tab, setTab] = useState("生产看板");
  const [query, setQuery] = useState("");
  const [orderScope, setOrderScope] = useState("current");
  const [showOrderForm, setShowOrderForm] = useState(false);
  const [draft, setDraft] = useState(() => emptyDraft(DEFAULT_PROCESS_TEMPLATE));

  useEffect(() => {
    apiJson("/api/session")
      .then((payload) => {
        setCurrentUser(payload.user || null);
        setSetupRequired(Boolean(payload.setupRequired));
      })
      .catch(() => {
        setCurrentUser(null);
      })
      .finally(() => setAuthChecked(true));
  }, []);

  useEffect(() => {
    if (!currentUser) {
      setStorageReady(false);
      return undefined;
    }
    let active = true;
    loadServerState()
      .then((state) => {
        if (!active) return;
        if (Array.isArray(state.gf_orders)) setOrders(state.gf_orders);
        if (Array.isArray(state.gf_materials)) setMaterials(normalizeMaterials(state.gf_materials));
        if (Array.isArray(state.gf_molds)) setMolds(normalizeMolds(state.gf_molds));
        if (Array.isArray(state.gf_templates)) setTemplates(clonePlan(state.gf_templates));
        if (Array.isArray(state.gf_exceptions)) setExceptions(ensureSampleExceptions(state.gf_exceptions));
        if (Array.isArray(state.gf_inventory_logs)) setInventoryLogs(state.gf_inventory_logs);
      })
      .catch((error) => {
        console.warn("本地数据库不可用，临时使用浏览器缓存：", error);
      })
      .finally(() => {
        if (active) setStorageReady(true);
      });
    return () => {
      active = false;
    };
  }, [currentUser]);

  function persistState(key, value) {
    if (!storageReady || !currentUser || currentUser.role === "viewer") return;
    saveLocal(key, value);
    saveServerState({ [key]: value }).catch((error) => {
      console.warn("保存到本地数据库失败，已保留浏览器缓存：", error);
    });
  }
  function logAction(action, module, targetId = "", targetName = "", beforeData = null, afterData = null) {
    if (!currentUser) return;
    writeOperationLog({ action, module, targetId, targetName, beforeData, afterData });
  }

  useEffect(() => persistState("gf_orders", orders), [orders, storageReady]);
  useEffect(() => persistState("gf_materials", materials), [materials, storageReady]);
  useEffect(() => persistState("gf_molds", molds), [molds, storageReady]);
  useEffect(() => persistState("gf_templates", templates), [templates, storageReady]);
  useEffect(() => persistState("gf_exceptions", exceptions), [exceptions, storageReady]);
  useEffect(() => persistState("gf_inventory_logs", inventoryLogs), [inventoryLogs, storageReady]);

  const enrichedOrders = useMemo(() => orders.map((order) => {
    const tasks = buildTasks(order, templates);
    const delay = estimateDelay(order, tasks);
    return { ...order, tasks, delay, risk: getRisk(order, tasks) };
  }), [orders, templates]);
  const archivedOrders = useMemo(() => enrichedOrders.filter(isArchivedOrder), [enrichedOrders]);
  const activeOrders = useMemo(() => enrichedOrders.filter((order) => !isArchivedOrder(order)), [enrichedOrders]);
  const scheduleOrders = useMemo(() => enrichedOrders.filter((order) => !["已出货", "作废", "预增订单"].includes(order.status)), [enrichedOrders]);
  const visibleTasks = useMemo(() => scheduleOrders.flatMap((order) => order.tasks), [scheduleOrders]);
  const orderMatchesSearch = (order) => matchesQuery([
      order.orderNo,
      order.customer,
      order.intention,
      order.model,
      order.color,
      order.status,
      order.priority,
      order.materialStatus,
      order.moldStatus,
      order.currentIssue,
      order.sourceNote,
    ], query);
  const filteredOrders = useMemo(() => {
    const source = query.trim() ? enrichedOrders : activeOrders;
    if (!query.trim()) return source;
    return source.filter(orderMatchesSearch);
  }, [enrichedOrders, activeOrders, query]);
  const orderManageOrders = useMemo(() => {
    const source = orderScope === "archived" ? archivedOrders : orderScope === "all" ? enrichedOrders : activeOrders;
    return query.trim() ? source.filter(orderMatchesSearch) : source;
  }, [orderScope, archivedOrders, enrichedOrders, activeOrders, query]);
  const orderScopeCounts = { current: activeOrders.length, archived: archivedOrders.length, all: enrichedOrders.length };
  const operationalOrders = useMemo(() => activeOrders.filter((order) => !["已出货", "作废"].includes(order.status)), [activeOrders]);
  const reminders = useMemo(() => buildReminders(operationalOrders, materials, molds), [operationalOrders, materials, molds]);
  const stats = { total: activeOrders.length, preOrders: activeOrders.filter((order) => order.status === "预增订单").length, highRisk: activeOrders.filter((order) => order.risk === "高风险").length, midRisk: activeOrders.filter((order) => order.risk === "中风险").length, reminders: reminders.length, archived: archivedOrders.length, exceptions: exceptions.filter((item) => item.status !== "已解决").length };

  function openOrderForm(orderType = "正式订单") { setDraft({ ...emptyDraft(templates), orderType }); setShowOrderForm(true); }
  function applyOrderReservation(order, requirements) {
    if (!requirements.length) return;
    setMaterials((prev) => prev.map((item) => {
      const totalReserved = requirements.filter((req) => req.materialId === item.id).reduce((sum, req) => sum + Number(req.quantity || 0), 0);
      return totalReserved ? normalizeMaterial({ ...item, reserved: Number(item.reserved || 0) + totalReserved }) : item;
    }));
    setInventoryLogs((prev) => [
      ...requirements.map((req) => ({ id: uid(), type: "预占", materialId: req.materialId, materialName: `${req.name} · ${req.spec}`, sku: req.sku, quantity: -Number(req.quantity || 0), operator: "系统", note: `${order.orderNo} 正式订单预减库存`, createdAt: new Date().toLocaleString() })),
      ...prev,
    ]);
  }
  function createOrder() {
    const isPreOrder = draft.orderType === "预增订单";
    const requirements = isPreOrder ? [] : normalizeRequirements(draft.materialRequirements).map((req) => {
      const material = materials.find((item) => item.id === req.materialId);
      return { ...req, sku: material?.sku || req.sku, name: material?.name || req.name, spec: material?.spec || req.spec, unit: material?.unit || req.unit || "个", purchaseDays: Math.max(1, Number(req.purchaseDays || material?.purchaseDays || 3)) };
    });
    const computedMaterialStatus = requirements.length ? summarizeMaterialStatus(requirements, materials) : draft.materialStatus;
    const prefix = isPreOrder ? "YD" : "DD";
    const orderNo = `${prefix}${todayISO().replace(/-/g, "")}-${String(orders.length + 1).padStart(3, "0")}`;
    const issue = computedMaterialStatus !== "齐套" ? "物料未齐套或库存不足" : draft.moldStatus !== "可用" ? "模具不可用" : "";
    const intention = String(draft.intention || draft.model || "").trim();
    const order = { id: uid(), orderNo, orderType: draft.orderType, customer: draft.customer || "未填写客户", intention, model: isPreOrder ? intention || "意向单" : draft.model || "未填写型号", color: isPreOrder ? "" : draft.color || "未填写颜色", quantity: isPreOrder ? 0 : Number(draft.quantity || 0), deliveryDate: draft.deliveryDate || todayISO(), priority: draft.priority, status: isPreOrder ? "预增订单" : "待排产", materialStatus: isPreOrder ? "未确认" : computedMaterialStatus, moldStatus: isPreOrder ? "未确认" : draft.moldStatus, currentIssue: isPreOrder ? "预增订单待确认，未进入正式排产" : issue, followUpDate: draft.followUpDate || addDays(todayISO(), 7), sourceNote: draft.sourceNote || "", preOrderImages: isPreOrder ? draft.preOrderImages || [] : [], createdAt: todayISO(), materialRequirements: requirements, processPlan: isPreOrder ? [] : normalizePlan(draft.processPlan), taskOverrides: {} };
    if (!isPreOrder) applyOrderReservation(order, requirements);
    setOrders((prev) => [order, ...prev]);
    logAction(isPreOrder ? "新增预增订单" : "新增订单", "订单管理", order.id, order.orderNo, null, order);
    setShowOrderForm(false);
  }
  function convertPreOrder(orderId) {
    const before = orders.find((order) => order.id === orderId);
    if (!before) return;
    const requirements = normalizeRequirements(before.materialRequirements);
    applyOrderReservation(before, requirements);
    const after = { ...before, orderType: "正式订单", status: "待排产", currentIssue: "由预增订单转入，请补全正式订单信息", processPlan: clonePlan(templates), convertedAt: new Date().toLocaleString() };
    setOrders((prev) => prev.map((order) => order.id === orderId ? after : order));
    logAction("预增订单转正式订单", "订单管理", orderId, before.orderNo, before, after);
  }
  function updateOrderStatus(orderId, status) {
    const before = orders.find((order) => order.id === orderId);
    const patch = status === "已出货" ? { status, shippedAt: todayISO() } : { status };
    setOrders((prev) => prev.map((order) => order.id === orderId ? { ...order, ...patch } : order));
    if (before) logAction("修改订单状态", "订单管理", orderId, before.orderNo, before, { ...before, ...patch });
  }
  function releaseOrderReservation(order) {
    const requirements = normalizeRequirements(order.materialRequirements);
    if (!requirements.length) return;
    setMaterials((prev) => prev.map((item) => {
      const released = requirements.filter((req) => req.materialId === item.id).reduce((sum, req) => sum + Number(req.quantity || 0), 0);
      return released ? normalizeMaterial({ ...item, reserved: Math.max(0, Number(item.reserved || 0) - released) }) : item;
    }));
    setInventoryLogs((prev) => [
      ...requirements.map((req) => ({ id: uid(), type: "释放预占", materialId: req.materialId, materialName: `${req.name} · ${req.spec}`, sku: req.sku, quantity: Number(req.quantity || 0), operator: currentUser?.name || "系统", note: `${order.orderNo} 作废订单释放预占库存`, createdAt: new Date().toLocaleString() })),
      ...prev,
    ]);
  }
  function cancelOrder(orderId) {
    const before = orders.find((order) => order.id === orderId);
    if (!before || before.status === "作废") return;
    const after = { ...before, status: "作废", currentIssue: "订单已作废，不再参与排产和库存预占", canceledAt: todayISO() };
    if (before.status !== "预增订单" && before.status !== "已出货") releaseOrderReservation(before);
    setOrders((prev) => prev.map((order) => order.id === orderId ? after : order));
    logAction("作废订单", "订单管理", orderId, before.orderNo, before, after);
  }
  function updateTaskStatus(orderId, taskId, status, extra = {}) {
    const beforeOrder = orders.find((order) => order.id === orderId);
    const beforeTask = beforeOrder ? buildTasks(beforeOrder, templates).find((task) => task.id === taskId) : null;
    setOrders((prev) => prev.map((order) => {
      if (order.id !== orderId) return order;
      const taskOverrides = { ...(order.taskOverrides || {}) };
      taskOverrides[taskId] = { ...(taskOverrides[taskId] || {}), status, ...extra };
      let orderStatus = order.status;
      let issue = order.currentIssue;
      if (status === "进行中" && order.status !== "异常暂停") orderStatus = "生产中";
      if (status === "异常") { orderStatus = "异常暂停"; issue = extra.exceptionNote || "工序发生异常，等待处理"; }
      if (status === "已完成" && order.status !== "异常暂停") orderStatus = "生产中";
      return { ...order, status: orderStatus, currentIssue: issue, taskOverrides };
    }));
    const action = status === "进行中" ? "工序开始" : status === "暂停" ? "工序暂停" : status === "已完成" ? "工序完成" : status === "异常" ? "上报异常" : "修改工序";
    if (beforeOrder && beforeTask) logAction(action, "排产计划", taskId, `${beforeOrder.orderNo} · ${beforeTask.name}`, beforeTask, { ...beforeTask, status, ...extra });
  }
  function createTaskException(order, task) {
    if (!order || !task) return false;
    const note = `${task.name}发生异常，需${task.department}处理`;
    const exception = { id: uid(), orderId: order.id, taskId: task.id, orderNo: order.orderNo, type: `${task.name}异常`, desc: note, owner: task.department, status: "待处理", createdAt: new Date().toLocaleString() };
    setExceptions((prev) => [exception, ...prev]);
    updateTaskStatus(order.id, task.id, "异常", { exceptionNote: note });
    logAction("上报异常", "异常处理", exception.id, `${order.orderNo} · ${task.name}`, null, exception);
    return true;
  }
  function createOrderException(order) {
    const task = buildTasks(order, templates).find((item) => item.status !== "已完成");
    if (createTaskException(order, task)) return;
    const note = "订单已完成全部工序，请在异常处理中记录整单异常";
    setExceptions((prev) => [{ id: uid(), orderId: order.id, taskId: "", orderNo: order.orderNo, type: "整单异常", desc: note, owner: "生产主管", status: "待处理", createdAt: new Date().toLocaleString() }, ...prev]);
  }
  function resolveTaskException(orderId, taskId) {
    setOrders((prev) => prev.map((order) => {
      if (order.id !== orderId) return order;
      const taskOverrides = { ...(order.taskOverrides || {}) };
      taskOverrides[taskId] = { ...(taskOverrides[taskId] || {}), status: "进行中", exceptionNote: "", resolvedAt: new Date().toLocaleString() };
      return { ...order, status: "生产中", currentIssue: "", taskOverrides };
    }));
    setExceptions((prev) => prev.map((item) => item.orderId === orderId && item.taskId === taskId && item.status !== "已解决" ? { ...item, status: "已解决", resolvedAt: new Date().toLocaleString() } : item));
    const order = orders.find((item) => item.id === orderId);
    logAction("解决异常并恢复生产", "异常处理", taskId, order?.orderNo || taskId, null, { orderId, taskId });
  }
  function updateDraftProcess(index, field, value) {
    setDraft((prev) => {
      const plan = clonePlan(prev.processPlan);
      plan[index] = { ...plan[index], [field]: ["days", "remindHours"].includes(field) ? Number(value || 1) : value };
      return { ...prev, processPlan: plan };
    });
  }
  function addMaterial(item) {
    const material = normalizeMaterial({ ...item, id: uid() });
    setMaterials((prev) => [material, ...prev]);
    logAction("新增配件", "物料配件", material.id, materialLabel(material), null, material);
  }
  function receiveMaterial(receipt) {
    const material = materials.find((item) => item.id === receipt.materialId);
    if (!material || Number(receipt.quantity || 0) <= 0) return;
    setMaterials((prev) => prev.map((item) => item.id === receipt.materialId ? normalizeMaterial({ ...item, stock: Number(item.stock || 0) + Number(receipt.quantity || 0), expectedArrival: "", status: "齐套" }) : item));
    setInventoryLogs((prev) => [{ id: uid(), type: "入库", materialId: material.id, materialName: `${material.name} · ${material.spec}`, sku: material.sku, quantity: Number(receipt.quantity || 0), operator: receipt.operator || "仓库", note: receipt.note || "采购入库", createdAt: new Date().toLocaleString() }, ...prev]);
    logAction("配件入库", "物料配件", material.id, materialLabel(material), material, { ...material, quantity: Number(receipt.quantity || 0), receipt });
  }
  function adjustMaterial(adjustment) {
    const before = materials.find((item) => item.id === adjustment.materialId);
    if (!before) return;
    const after = normalizeMaterial({
      ...before,
      sku: adjustment.sku || before.sku,
      category: adjustment.category || before.category,
      name: adjustment.name || before.name,
      spec: adjustment.spec || before.spec,
      unit: adjustment.unit || before.unit,
      stock: Number(adjustment.stock || 0),
      reserved: Number(adjustment.reserved || 0),
      safety: Number(adjustment.safety || 0),
      purchaseDays: Number(adjustment.purchaseDays || before.purchaseDays || 1),
      expectedArrival: adjustment.expectedArrival || "",
      status: adjustment.status || before.status,
      supplier: adjustment.supplier || before.supplier,
      location: adjustment.location || before.location,
    });
    const delta = Number(after.stock || 0) - Number(before.stock || 0);
    setMaterials((prev) => prev.map((item) => item.id === before.id ? after : item));
    setInventoryLogs((prev) => [{ id: uid(), type: adjustment.type || "库存调整", materialId: before.id, materialName: `${before.name} · ${before.spec}`, sku: before.sku, quantity: delta, operator: adjustment.operator || currentUser?.name || "系统", note: adjustment.note || `库存由 ${before.stock}${before.unit} 调整为 ${after.stock}${after.unit}`, createdAt: new Date().toLocaleString() }, ...prev]);
    logAction("编辑配件", "物料配件", before.id, materialLabel(before), before, after);
  }
  function deleteMaterial(materialId) {
    const before = materials.find((item) => item.id === materialId);
    if (!before) return;
    setMaterials((prev) => prev.filter((item) => item.id !== materialId));
    logAction("删除配件", "物料配件", before.id, materialLabel(before), before, null);
  }
  function resetDemo() { setOrders(defaultOrders()); setMaterials(normalizeMaterials(defaultMaterials())); setMolds(normalizeMolds(defaultMolds())); setExceptions(ensureSampleExceptions([])); setInventoryLogs(defaultInventoryLogs()); setTemplates(clonePlan(DEFAULT_PROCESS_TEMPLATE)); }
  async function handleLogout() {
    await apiJson("/api/logout", { method: "POST", body: "{}" }).catch(() => {});
    setCurrentUser(null);
    setStorageReady(false);
    setTab("生产看板");
  }

  if (!authChecked) {
    return <div className="flex min-h-screen items-center justify-center bg-slate-50 text-slate-500">正在检查登录状态...</div>;
  }

  if (!currentUser) {
    return <AuthScreen setupRequired={setupRequired} onAuthed={(user) => { setCurrentUser(user); setSetupRequired(false); }} />;
  }

  const isWorkerRoute = typeof window !== "undefined" && window.location.pathname.startsWith("/worker");
  if (currentUser.role === "worker" || isWorkerRoute) {
    return <WorkerApp user={currentUser} orders={scheduleOrders} exceptions={exceptions} query={query} setQuery={setQuery} onTaskStatus={updateTaskStatus} onTaskException={createTaskException} onLogout={handleLogout} />;
  }

  const tabs = ROLE_TABS[currentUser.role] || ROLE_TABS.viewer;
  const activeTab = tabs.includes(tab) ? tab : tabs[0];
  const canEditTab = ROLE_WRITE_TABS[currentUser.role]?.has(activeTab) || false;

  return (
    <div className="min-h-screen bg-[radial-gradient(circle_at_top_left,#e0f2fe_0,#f8fafc_32%,#eef2ff_100%)] text-slate-900">
      <Header user={currentUser} canEdit={ROLE_WRITE_TABS[currentUser.role]?.has("订单管理")} onLogout={handleLogout} onNewOrder={() => openOrderForm("正式订单")} onPreOrder={() => openOrderForm("预增订单")} />
      <main className="mx-auto max-w-[1600px] px-2.5 py-3 sm:px-5 sm:py-6 xl:px-8">
        <Stats stats={stats} />
        <Nav tabs={tabs} tab={activeTab} setTab={setTab} query={query} setQuery={setQuery} />
        {activeTab === "生产看板" && <Dashboard orders={filteredOrders} reminders={reminders} tasks={visibleTasks} />}
        {activeTab === "订单管理" && <OrdersTable orders={orderManageOrders} scope={orderScope} setScope={setOrderScope} counts={orderScopeCounts} canEdit={canEditTab} onStatus={updateOrderStatus} onCancel={cancelOrder} onException={createOrderException} onConvertPreOrder={convertPreOrder} />}
        {activeTab === "排产计划" && <Schedule orders={scheduleOrders} tasks={visibleTasks} canEdit={canEditTab} onTaskStatus={updateTaskStatus} onTaskException={createTaskException} onResolveTaskException={resolveTaskException} />}
        {activeTab === "物料配件" && <Materials materials={materials} canEdit={canEditTab} canDelete={currentUser.role === "admin"} setMaterials={setMaterials} inventoryLogs={inventoryLogs} onAddMaterial={addMaterial} onReceive={receiveMaterial} onAdjustMaterial={adjustMaterial} onDeleteMaterial={deleteMaterial} onLog={logAction} />}
        {activeTab === "模具管理" && <Molds molds={molds} canEdit={canEditTab} setMolds={setMolds} onLog={logAction} />}
        {activeTab === "异常处理" && <Exceptions exceptions={exceptions} canEdit={canEditTab} setExceptions={setExceptions} onResolveTaskException={resolveTaskException} onLog={logAction} />}
        {activeTab === "提醒中心" && <Reminders reminders={reminders} />}
        {activeTab === "环节设置" && <ProcessSettings templates={templates} canEdit={canEditTab} setTemplates={setTemplates} onLog={logAction} />}
        {activeTab === "操作日志" && <OperationLogs canReset={currentUser.role === "admin"} onReset={resetDemo} />}
        {activeTab === "用户管理" && currentUser.role === "admin" && <UserManagement />}
      </main>
      {showOrderForm && ROLE_WRITE_TABS[currentUser.role]?.has("订单管理") && <OrderModal draft={draft} setDraft={setDraft} materials={materials} onClose={() => setShowOrderForm(false)} onSave={createOrder} onProcessUpdate={updateDraftProcess} />}
    </div>
  );
}

function AuthScreen({ setupRequired, onAuthed }) {
  const [form, setForm] = useState({ username: "", name: "", password: "" });
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  async function submit(event) {
    event.preventDefault();
    setBusy(true);
    setError("");
    try {
      const payload = await apiJson(setupRequired ? "/api/setup" : "/api/login", {
        method: "POST",
        body: JSON.stringify(form),
      });
      onAuthed(payload.user);
    } catch (err) {
      setError(err.message);
    } finally {
      setBusy(false);
    }
  }
  return <div className="flex min-h-screen items-center justify-center bg-slate-100 px-4 py-8"><form onSubmit={submit} className="w-full max-w-md rounded-3xl bg-white p-6 shadow-xl"><div><h1 className="text-xl font-bold">三和眼镜管理系统</h1><p className="mt-2 text-sm text-slate-500">{setupRequired ? "首次使用，请创建管理员账号。" : "请输入账号密码登录。"}</p></div><div className="mt-6 space-y-4"><FormInput label="账号" value={form.username} onChange={(value) => setForm({ ...form, username: value })} />{setupRequired && <FormInput label="姓名" value={form.name} onChange={(value) => setForm({ ...form, name: value })} />}<FormInput label="密码" type="password" value={form.password} onChange={(value) => setForm({ ...form, password: value })} />{error && <div className="rounded-2xl bg-red-50 px-4 py-3 text-sm text-red-700">{error}</div>}<Button type="submit" className="w-full" disabled={busy}>{busy ? "处理中..." : setupRequired ? "创建管理员并登录" : "登录"}</Button></div></form></div>;
}

function Header({ user, canEdit, onLogout, onNewOrder, onPreOrder }) {
  return <header className="sticky top-0 z-20 border-b border-white/70 bg-white/75 shadow-sm shadow-sky-100/60 backdrop-blur-2xl"><div className="mx-auto flex max-w-[1600px] flex-col gap-2 px-2.5 py-2.5 sm:gap-3 sm:px-5 sm:py-3 md:flex-row md:items-center md:justify-between xl:px-8"><div><h1 className="text-base font-semibold tracking-tight text-slate-950 sm:text-xl">三和眼镜管理系统</h1><p className="text-[11px] text-slate-500 sm:text-sm">订单排产 · 自定义流程 · 工序操作 · 异常提醒</p></div><div className="grid grid-cols-2 gap-1.5 sm:flex sm:items-center sm:gap-2"><div className="col-span-2 rounded-full border border-white/80 bg-white/70 px-2.5 py-1.5 text-xs text-slate-600 shadow-sm sm:col-span-1 sm:px-3 sm:py-2">{user.name} · {roleLabel(user.role)}</div>{canEdit && <Button variant="outline" onClick={onPreOrder} className="w-full border-violet-200 bg-violet-50/90 text-violet-700 hover:bg-violet-100 sm:w-auto">预增订单</Button>}{canEdit && <Button onClick={onNewOrder} className="w-full sm:w-auto">新增订单</Button>}<Button variant="outline" onClick={onLogout} className="w-full sm:w-auto">退出</Button></div></div></header>;
}
function Stats({ stats }) {
  return <div className="mb-3 grid grid-cols-3 gap-2 sm:mb-6 sm:grid-cols-2 sm:gap-3 md:grid-cols-7 md:gap-4"><StatCard title="当前订单" value={stats.total} /><StatCard title="预增订单" value={stats.preOrders} warn /><StatCard title="高风险订单" value={stats.highRisk} danger /><StatCard title="中风险订单" value={stats.midRisk} warn /><StatCard title="当前提醒" value={stats.reminders} warn /><StatCard title="历史归档" value={stats.archived} /><StatCard title="未解决异常" value={stats.exceptions} danger /></div>;
}
function Nav({ tabs, tab, setTab, query, setQuery }) {
  return <div className="mb-3 space-y-2.5 sm:mb-5 sm:space-y-3"><div className="-mx-2.5 overflow-x-auto px-2.5 sm:mx-0 sm:px-0"><div className="flex min-w-max gap-1.5 rounded-2xl border border-white/70 bg-white/55 p-1 shadow-sm backdrop-blur sm:flex-wrap sm:gap-2">{tabs.map((name) => <button key={name} type="button" onClick={() => setTab(name)} className={`rounded-xl px-2.5 py-1.5 text-xs font-medium transition sm:px-4 sm:py-2 sm:text-sm ${tab === name ? "bg-slate-950 text-white shadow-lg shadow-slate-300/50" : "text-slate-600 hover:bg-white/80"}`}>{name}</button>)}</div></div><input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="搜索订单、客户、型号..." className="w-full rounded-2xl border border-white/80 bg-white/80 px-3 py-2 text-sm outline-none shadow-sm backdrop-blur focus:ring-2 focus:ring-sky-200 sm:py-2.5 md:w-80" /></div>;
}
function Button({ children, onClick, variant = "default", size = "md", className = "", type = "button", disabled = false }) {
  const sizes = size === "sm" ? "px-2.5 py-1.5 text-xs sm:px-3 sm:py-2" : "px-3 py-2 text-xs sm:px-4 sm:py-2.5 sm:text-sm";
  const styles = variant === "outline" ? "border border-slate-200 bg-white/75 text-slate-700 shadow-sm hover:bg-white" : "bg-slate-950 text-white shadow-lg shadow-slate-300/60 hover:bg-slate-800";
  return <button type={type} disabled={disabled} onClick={onClick} className={`inline-flex items-center justify-center rounded-full font-medium transition disabled:cursor-not-allowed disabled:opacity-50 ${sizes} ${styles} ${className}`}>{children}</button>;
}
function Card({ children, className = "" }) { return <div className={`border border-white/70 bg-white/78 backdrop-blur-xl ${className}`}>{children}</div>; }
function CardContent({ children, className = "" }) { return <div className={className}>{children}</div>; }
function StatCard({ title, value, danger, warn }) { return <Card className="rounded-2xl shadow-lg shadow-sky-100/50 sm:rounded-3xl"><CardContent className="p-2.5 sm:p-5"><p className="text-[11px] text-slate-500 sm:text-sm">{title}</p><p className={`text-lg font-semibold leading-tight sm:text-2xl ${danger ? "text-red-600" : warn ? "text-amber-600" : "text-slate-950"}`}>{value}</p></CardContent></Card>; }
function Panel({ title, children, className = "" }) { return <Card className={`rounded-2xl shadow-xl shadow-sky-100/50 sm:rounded-3xl ${className}`}><CardContent className="p-3 sm:p-5 xl:p-6"><h2 className="text-sm font-semibold tracking-tight text-slate-950 sm:text-lg">{title}</h2><div className="mt-2.5 sm:mt-4">{children}</div></CardContent></Card>; }
function Badge({ children, className = "" }) { return <span className={`inline-flex rounded-full border px-2.5 py-1 text-xs font-medium ${className}`}>{children}</span>; }
function DelayBadge({ delay }) { const d = delay?.delayDays || 0; return <Badge className={badgeClass("delay", d)}>{d ? `${delay.estimatedDelivery}，延${d}天` : "按期"}</Badge>; }
function OrderDot({ orderNo, small = false }) { return <span className={`mr-2 inline-block ${small ? "h-2.5 w-2.5" : "h-3 w-3"} rounded-full align-middle`} style={dotStyle(orderNo)} />; }
function OrderTag({ orderNo }) {
  const tone = orderTone(orderNo);
  return <span className="inline-flex max-w-full items-center rounded-full bg-white px-2 py-0.5 text-xs font-semibold sm:px-2.5 sm:py-1 sm:text-sm" style={{ color: tone.color, border: `1px solid ${tone.color}30` }}><OrderDot orderNo={orderNo} small />{orderNo}</span>;
}
function Empty({ text }) { return <div className="rounded-2xl border border-dashed bg-white p-5 text-center text-sm text-slate-400 sm:p-8">{text}</div>; }
function FieldLine({ label, value, children }) { return <div className="min-w-0"><p className="text-[11px] text-slate-400 sm:text-xs">{label}</p><div className="mt-0.5 truncate text-xs font-medium text-slate-700 sm:mt-1 sm:text-sm">{children ?? value}</div></div>; }
function ExcelImportBox({ title, hint, columns, parseRows, onConfirm, onExportTemplate, onExportData }) {
  const [open, setOpen] = useState(false);
  const [fileName, setFileName] = useState("");
  const [preview, setPreview] = useState([]);
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);

  async function pickFile(event) {
    const file = event.target.files?.[0];
    event.target.value = "";
    setError("");
    setMessage("");
    setPreview([]);
    if (!file) return;
    setFileName(file.name);
    setBusy(true);
    try {
      const rows = await readExcelRows(file);
      const parsed = parseRows(rows);
      if (!parsed.length) {
        setError("没有识别到可导入的数据，请检查表头和第一张工作表。");
        return;
      }
      setPreview(parsed);
      setMessage(`已识别 ${parsed.length} 条，确认后写入系统。`);
    } catch (err) {
      setError(`读取失败：${err.message}`);
    } finally {
      setBusy(false);
    }
  }
  function confirmImport() {
    if (!preview.length) return;
    const result = onConfirm(preview);
    setMessage(`导入完成：新增 ${result?.added || 0} 条，更新 ${result?.updated || 0} 条。`);
    setPreview([]);
  }
  function close() {
    setOpen(false);
    setPreview([]);
    setError("");
    setMessage("");
    setFileName("");
  }

  const modal = <div className="fixed inset-0 z-[999] flex items-center justify-center bg-slate-950/35 p-3 backdrop-blur-sm"><div className="max-h-[84vh] w-full max-w-5xl overflow-hidden rounded-3xl border border-white/80 bg-white shadow-2xl shadow-slate-500/30"><div className="border-b px-4 py-3 sm:px-6 sm:py-4"><div className="flex items-start justify-between gap-3"><div><h3 className="font-semibold text-slate-950">{title}</h3><p className="mt-1 hidden text-sm text-slate-500 sm:block">{hint}</p></div><button type="button" onClick={close} className="rounded-full px-3 py-1 text-xl leading-none hover:bg-slate-100">×</button></div><div className="mt-3 grid grid-cols-2 gap-2 sm:flex sm:flex-wrap sm:items-center"><label className="inline-flex cursor-pointer items-center justify-center rounded-full border border-slate-200 bg-slate-950 px-3 py-2 text-xs font-medium text-white shadow-sm transition hover:bg-slate-800 sm:px-4 sm:py-2.5 sm:text-sm">选择Excel<input type="file" accept=".xlsx,.xls,.csv" onChange={pickFile} className="hidden" /></label><Button variant="outline" onClick={onExportTemplate}>导出模板</Button>{onExportData && <Button variant="outline" onClick={onExportData}>导出现有数据</Button>}{preview.length > 0 && <Button onClick={confirmImport}>确认导入</Button>}</div><p className="mt-2 text-xs text-slate-400">支持 .xlsx / .xls / .csv；模板说明在导出的 Excel 里。</p></div><div className="max-h-[calc(84vh-150px)] overflow-y-auto p-4 sm:max-h-[calc(84vh-170px)] sm:p-6">{fileName && <p className="break-all text-xs text-slate-500">文件：{fileName}</p>}{busy && <p className="text-sm text-slate-500">正在读取...</p>}{message && <p className="text-sm text-emerald-700">{message}</p>}{error && <p className="text-sm text-red-700">{error}</p>}{preview.length > 0 && <div className="mt-4 overflow-auto rounded-2xl border bg-white"><table className="w-full min-w-[760px] text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr>{columns.map((column) => <th key={column.key} className="p-3">{column.label}</th>)}</tr></thead><tbody>{preview.slice(0, 8).map((item, index) => <tr key={item.id || index} className="border-t">{columns.map((column) => <td key={column.key} className="p-3">{column.render ? column.render(item) : item[column.key] || "-"}</td>)}</tr>)}</tbody></table>{preview.length > 8 && <p className="border-t px-3 py-2 text-xs text-slate-400">仅预览前 8 条，其余会一起导入。</p>}</div>}</div></div></div>;
  return <><Button size="sm" variant="outline" onClick={() => setOpen(true)}>Excel</Button>{open && typeof document !== "undefined" ? createPortal(modal, document.body) : null}</>;
}

function Dashboard({ orders, reminders, tasks }) {
  const todayTasks = tasks.filter((task) => task.plannedStart <= todayISO() && task.plannedEnd >= todayISO()).slice(0, 12);
  const risks = orders.filter((order) => order.status !== "已出货" && order.risk !== "正常");
  return <div className="grid items-start gap-3 sm:gap-5 xl:grid-cols-12"><div className="space-y-3 sm:space-y-5 xl:col-span-8"><Panel title="风险订单"><OrdersMiniTable orders={risks} /></Panel><Panel title="今日生产任务"><TaskGrid tasks={todayTasks} relaxed /></Panel></div><Panel title="紧急提醒" className="xl:col-span-4"><ReminderList reminders={reminders.slice(0, 8)} compact /></Panel></div>;
}
function WorkerApp({ user, orders, exceptions, query, setQuery, onTaskStatus, onTaskException, onLogout }) {
  const orderMap = Object.fromEntries(orders.map((order) => [order.id, order]));
  const allTasks = orders.flatMap((order) => order.tasks);
  const todayTasks = allTasks.filter((task) => task.status !== "已完成" && task.plannedStart <= todayISO() && task.plannedEnd >= todayISO());
  const runningTasks = allTasks.filter((task) => ["进行中", "暂停"].includes(task.status));
  const pendingExceptions = exceptions.filter((item) => item.status !== "已解决");
  const searchedOrders = query.trim() ? orders.filter((order) => matchesQuery([order.orderNo, order.customer, order.model, order.color, order.status], query)).slice(0, 12) : [];
  return <div className="min-h-screen bg-slate-50 text-slate-900"><header className="sticky top-0 z-20 border-b bg-white/95 backdrop-blur"><div className="mx-auto flex max-w-5xl items-center justify-between gap-3 px-3 py-3 sm:px-5"><div><h1 className="text-lg font-bold">员工端</h1><p className="text-xs text-slate-500">{user.name} · {roleLabel(user.role)}</p></div><Button variant="outline" onClick={onLogout}>退出</Button></div></header><main className="mx-auto max-w-5xl space-y-5 px-3 py-4 sm:px-5"><div className="grid grid-cols-3 gap-3"><StatCard title="今日任务" value={todayTasks.length} /><StatCard title="进行中" value={runningTasks.length} warn /><StatCard title="待处理异常" value={pendingExceptions.length} danger={pendingExceptions.length > 0} /></div><Panel title="搜索/扫码订单"><input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="输入或扫码订单号、型号..." className="w-full rounded-xl border bg-white px-3 py-3 text-base outline-none focus:ring-2 focus:ring-slate-300" />{searchedOrders.length > 0 && <div className="mt-3 grid gap-2">{searchedOrders.map((order) => <div key={order.id} className="rounded-xl border bg-white px-3 py-2 text-sm"><span className="font-semibold">{order.orderNo}</span><span className="ml-2 text-slate-500">{order.customer} · {order.model} · {order.status}</span></div>)}</div>}</Panel><Panel title="今日任务"><TaskGrid tasks={todayTasks} orderMap={orderMap} onTaskStatus={onTaskStatus} onTaskException={onTaskException} workerMode /></Panel><Panel title="进行中任务"><TaskGrid tasks={runningTasks} orderMap={orderMap} onTaskStatus={onTaskStatus} onTaskException={onTaskException} workerMode /></Panel><Panel title="待处理异常"><div className="space-y-3">{!pendingExceptions.length && <Empty text="暂无待处理异常" />}{pendingExceptions.map((item) => <div key={item.id} className="rounded-2xl border bg-white p-4"><p className="font-semibold">{item.orderNo} · {item.type}</p><p className="mt-1 text-sm text-slate-500">{item.desc}</p><p className="mt-1 text-xs text-slate-400">负责人：{item.owner} · {item.createdAt}</p></div>)}</div></Panel></main></div>;
}
function OrdersMiniTable({ orders }) {
  if (!orders.length) return <Empty text="当前没有风险订单" />;
  return <><div className="space-y-2.5 md:hidden">{orders.map((order) => <OrderSummaryCard key={order.id} order={order} />)}</div><div className="hidden overflow-auto rounded-2xl border bg-white md:block"><table className="w-full min-w-[760px] border-separate border-spacing-y-1 text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">订单</th><th>客户</th><th>原交期/提醒</th><th>预计交货</th><th>风险</th><th>原因</th></tr></thead><tbody>{orders.map((order) => <tr key={order.id} className="rounded-2xl" style={orderRowStyle(order)}><td className="p-3 font-medium"><OrderTag orderNo={order.orderNo} /></td><td>{order.customer}</td><td>{order.status === "预增订单" ? order.followUpDate || "-" : order.deliveryDate}</td><td>{order.status === "预增订单" ? <Badge className={badgeClass("status", "预增订单")}>待确认</Badge> : <DelayBadge delay={order.delay} />}</td><td><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></td><td className="max-w-xs truncate text-slate-500">{order.delay.reasons[0] || order.currentIssue || "存在风险"}</td></tr>)}</tbody></table></div></>;
}
function OrdersTable({ orders, scope, setScope, counts, canEdit, onStatus, onCancel, onException, onConvertPreOrder }) {
  function confirmCancel(order) {
    if (window.confirm(`确定作废订单 ${order.orderNo} 吗？作废后会退出排产并释放已预占配件。`)) onCancel(order.id);
  }
  function renderActions(order) {
    if (order.status === "作废") return <span className="text-xs text-slate-400">已作废</span>;
    if (order.status === "已出货") return <span className="text-xs text-slate-400">已出货</span>;
    if (order.status === "预增订单") return <><Button size="sm" onClick={() => onConvertPreOrder(order.id)}>转正式订单</Button><Button size="sm" variant="outline" onClick={() => confirmCancel(order)}>作废</Button></>;
    return <><Button size="sm" variant="outline" onClick={() => onStatus(order.id, "生产中")}>整单开工</Button><Button size="sm" variant="outline" onClick={() => onException(order)}>报异常</Button><Button size="sm" variant="outline" onClick={() => confirmCancel(order)}>作废</Button><Button size="sm" onClick={() => onStatus(order.id, "已出货")}>出货</Button></>;
  }
  const scopes = [{ key: "current", label: "当前订单", count: counts.current }, { key: "archived", label: "历史归档", count: counts.archived }, { key: "all", label: "全部订单", count: counts.all }];
  return <Panel title="订单管理"><div className="mb-3 flex flex-col gap-2 sm:mb-4 sm:flex-row sm:items-center sm:justify-between"><div className="flex overflow-hidden rounded-full border border-slate-200 bg-white p-1 shadow-sm">{scopes.map((item) => <button key={item.key} type="button" onClick={() => setScope(item.key)} className={`rounded-full px-3 py-1.5 text-xs font-medium transition sm:px-4 sm:text-sm ${scope === item.key ? "bg-slate-950 text-white shadow" : "text-slate-500 hover:bg-slate-50"}`}>{item.label} {item.count}</button>)}</div><p className="text-xs text-slate-400">历史归档包含出货或作废超过30天的订单，搜索会按当前筛选范围查找。</p></div><div className="space-y-2.5 lg:hidden">{orders.map((order) => <OrderManageCard key={order.id} order={order} canEdit={canEdit} onStatus={onStatus} onCancel={confirmCancel} onException={onException} onConvertPreOrder={onConvertPreOrder} />)}</div><div className="hidden overflow-auto rounded-2xl border bg-white lg:block"><table className="w-full min-w-[1260px] border-separate border-spacing-y-1 text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">订单编号</th><th>客户</th><th>型号</th><th>颜色</th><th>数量</th><th>交期/提醒</th><th>预计交货</th><th>状态</th><th>风险</th><th>物料</th><th>模具</th>{canEdit && <th>操作</th>}</tr></thead><tbody>{orders.map((order) => <tr key={order.id} className="rounded-2xl" style={orderRowStyle(order)}><td className="p-3 font-medium"><OrderTag orderNo={order.orderNo} /></td><td>{order.customer}</td><td>{order.model}</td><td>{order.color}</td><td>{order.quantity}</td><td>{order.status === "预增订单" ? order.followUpDate || "-" : order.deliveryDate}</td><td>{order.status === "预增订单" ? <Badge className={badgeClass("status", "预增订单")}>待确认</Badge> : order.status === "作废" ? "-" : <DelayBadge delay={order.delay} />}</td><td><Badge className={badgeClass("status", order.status)}>{order.status}</Badge></td><td><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></td><td>{order.materialStatus}</td><td>{order.moldStatus}</td>{canEdit && <td className="space-x-2 whitespace-nowrap">{renderActions(order)}</td>}</tr>)}</tbody></table></div>{!orders.length && <div className="mt-3"><Empty text="当前筛选下没有订单" /></div>}</Panel>;
}
function OrderSummaryCard({ order }) {
  return <div className="rounded-2xl border border-white/80 bg-white p-3 shadow-sm sm:rounded-3xl sm:p-4" style={orderCardStyle(order)}><div className="flex items-start justify-between gap-2"><div className="min-w-0"><p className="font-semibold"><OrderTag orderNo={order.orderNo} /></p><p className="mt-1.5 truncate text-xs text-slate-500 sm:text-sm">{order.customer} · {order.intention || order.model}</p></div><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></div><div className="mt-3 grid grid-cols-2 gap-2 sm:mt-4 sm:gap-3"><FieldLine label={order.status === "预增订单" ? "提醒日期" : "原交期"} value={order.status === "预增订单" ? order.followUpDate || "-" : order.deliveryDate} /><FieldLine label="预计交货">{order.status === "预增订单" ? <Badge className={badgeClass("status", "预增订单")}>待确认</Badge> : <DelayBadge delay={order.delay} />}</FieldLine></div><PreOrderImages images={order.preOrderImages} compact /><p className="mt-2 truncate text-xs text-slate-500 sm:mt-3 sm:text-sm">{order.delay.reasons[0] || order.currentIssue || "存在风险"}</p></div>;
}
function OrderManageCard({ order, canEdit, onStatus, onCancel, onException, onConvertPreOrder }) {
  const pre = order.status === "预增订单";
  const closed = ["已出货", "作废"].includes(order.status);
  return <div className="rounded-2xl border border-white/80 bg-white p-3 shadow-sm sm:rounded-3xl sm:p-4" style={orderCardStyle(order)}><div className="flex items-start justify-between gap-2"><div className="min-w-0"><p className="font-semibold"><OrderTag orderNo={order.orderNo} /></p><p className="mt-1.5 truncate text-xs text-slate-500 sm:mt-2 sm:text-sm">{order.customer} · {order.intention || order.model}{!pre && order.color ? ` · ${order.color}` : ""}</p></div><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></div><div className="mt-3 grid grid-cols-2 gap-2 sm:mt-4 sm:gap-3">{!pre && <FieldLine label="数量" value={order.quantity} />}<FieldLine label="状态"><Badge className={badgeClass("status", order.status)}>{order.status}</Badge></FieldLine><FieldLine label={pre ? "提醒日期" : "原交期"} value={pre ? order.followUpDate || "-" : order.deliveryDate} /><FieldLine label="预计交货">{pre ? "待确认" : order.status === "作废" ? "-" : <DelayBadge delay={order.delay} />}</FieldLine>{!pre && <FieldLine label="物料" value={order.materialStatus} />}{!pre && <FieldLine label="模具" value={order.moldStatus} />}</div>{order.sourceNote && <p className="mt-2 truncate text-xs text-violet-700 sm:mt-3 sm:text-sm">备注：{order.sourceNote}</p>}<PreOrderImages images={order.preOrderImages} />{canEdit && !closed && <div className={`mt-3 grid gap-1.5 sm:mt-4 sm:gap-2 ${pre ? "grid-cols-2" : "grid-cols-2"}`}>{pre ? <><Button size="sm" onClick={() => onConvertPreOrder(order.id)}>转正式订单</Button><Button size="sm" variant="outline" onClick={() => onCancel(order)}>作废</Button></> : <><Button size="sm" variant="outline" onClick={() => onStatus(order.id, "生产中")}>开工</Button><Button size="sm" variant="outline" onClick={() => onException(order)}>异常</Button><Button size="sm" variant="outline" onClick={() => onCancel(order)}>作废</Button><Button size="sm" onClick={() => onStatus(order.id, "已出货")}>出货</Button></>}</div>}</div>;
}
function PreOrderImages({ images = [], compact = false }) {
  if (!Array.isArray(images) || !images.length) return null;
  return <div className={`mt-3 grid gap-2 ${compact ? "grid-cols-4" : "grid-cols-3 sm:grid-cols-4"}`}>{images.map((image) => <a key={image.id || image.name} href={image.dataUrl} target="_blank" rel="noreferrer" className="block overflow-hidden rounded-xl border bg-white"><img src={image.dataUrl} alt={image.name || "预增订单图片"} className="h-20 w-full object-cover" /></a>)}</div>;
}
function Schedule({ orders, tasks, canEdit, onTaskStatus, onTaskException, onResolveTaskException }) {
  const [mode, setMode] = useState("summary");
  const [selectedOrderId, setSelectedOrderId] = useState("");
  const orderMap = Object.fromEntries(orders.map((order) => [order.id, order]));
  const selectedOrder = orders.find((order) => order.id === selectedOrderId);
  return <Panel title="排产计划"><div className="mb-4 flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between"><div className="-mx-1 overflow-x-auto px-1"><div className="flex min-w-max gap-2 rounded-2xl border border-white/70 bg-white/60 p-1 shadow-sm backdrop-blur">{["summary", "detail"].map((item) => <button key={item} type="button" onClick={() => setMode(item)} className={`rounded-xl px-4 py-2 text-sm font-medium transition ${mode === item ? "bg-slate-950 text-white shadow-lg shadow-slate-300/50" : "text-slate-600 hover:bg-white"}`}>{item === "summary" ? "缩略信息" : "具化环节"}</button>)}</div></div><div className="text-sm text-slate-500">点击缩略订单可查看当前具体信息</div></div>{mode === "summary" ? <ScheduleSummary orders={orders} onSelect={setSelectedOrderId} /> : <><div className="-mx-1 mb-4 overflow-x-auto px-1"><div className="flex min-w-max gap-2 rounded-2xl border border-white/70 bg-white/55 p-3 shadow-sm backdrop-blur lg:flex-wrap lg:min-w-0">{orders.slice(0, 12).map((order) => <span key={order.id} className="inline-flex items-center gap-2 rounded-full border border-white/80 bg-white/80 px-3 py-1 text-xs text-slate-600 shadow-sm"><span className="h-2.5 w-2.5 rounded-full" style={dotStyle(order.orderNo)} />{order.orderNo} · {order.customer}</span>)}</div></div><TaskGrid tasks={tasks} orderMap={orderMap} onTaskStatus={canEdit ? onTaskStatus : null} onTaskException={canEdit ? onTaskException : null} onResolveTaskException={canEdit ? onResolveTaskException : null} /></>}{selectedOrder && <ScheduleInfoPopover order={selectedOrder} onClose={() => setSelectedOrderId("")} />}</Panel>;
}
function ScheduleSummary({ orders, onSelect }) {
  if (!orders.length) return <Empty text="暂无排产订单" />;
  return <div className="grid gap-3 md:grid-cols-2 xl:grid-cols-3">{orders.map((order) => {
    const tasks = order.tasks || [];
    const done = tasks.filter((task) => task.status === "已完成").length;
    const active = tasks.find((task) => ["进行中", "异常", "暂停"].includes(task.status)) || tasks.find((task) => task.status !== "已完成") || tasks.at(-1);
    const progress = tasks.length ? Math.round((done / tasks.length) * 100) : 0;
    return <button key={order.id} type="button" onClick={() => onSelect(order.id)} className="rounded-3xl border border-white/70 bg-white/75 p-4 text-left shadow-lg shadow-sky-100/50 backdrop-blur transition hover:-translate-y-0.5 hover:bg-white"><div className="flex items-start justify-between gap-3"><div><p className="font-semibold text-slate-950"><OrderDot orderNo={order.orderNo} />{order.orderNo}</p><p className="mt-1 text-sm text-slate-500">{order.customer} · {order.model}</p></div><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></div><div className="mt-4 h-2 overflow-hidden rounded-full bg-slate-100"><div className="h-full rounded-full bg-sky-500" style={{ width: `${progress}%` }} /></div><div className="mt-3 grid grid-cols-2 gap-3 text-sm"><FieldLine label="当前环节" value={active?.name || "暂无"} /><FieldLine label="状态"><Badge className={badgeClass("status", active?.status || order.status)}>{active?.status || order.status}</Badge></FieldLine><FieldLine label="计划完成" value={active?.plannedEnd || order.deliveryDate} /><FieldLine label="进度" value={`${done}/${tasks.length || 0}`} /></div>{order.currentIssue && <p className="mt-3 rounded-2xl bg-amber-50 px-3 py-2 text-sm text-amber-700">{order.currentIssue}</p>}</button>;
  })}</div>;
}
function ScheduleInfoPopover({ order, onClose }) {
  const tasks = order.tasks || [];
  const active = tasks.find((task) => ["进行中", "异常", "暂停"].includes(task.status)) || tasks.find((task) => task.status !== "已完成") || tasks.at(-1);
  return <div className="fixed inset-0 z-50 flex items-end bg-slate-950/25 p-3 backdrop-blur-sm sm:items-center sm:justify-center"><div className="w-full max-w-2xl rounded-3xl border border-white/80 bg-white/95 p-5 shadow-2xl shadow-slate-400/40"><div className="flex items-start justify-between gap-3"><div><p className="text-lg font-semibold text-slate-950">{order.orderNo} · {order.customer}</p><p className="mt-1 text-sm text-slate-500">{order.model} · {order.color} · {order.quantity}</p></div><Button size="sm" variant="outline" onClick={onClose}>关闭</Button></div><div className="mt-5 grid gap-3 sm:grid-cols-2"><FieldLine label="订单状态"><Badge className={badgeClass("status", order.status)}>{order.status}</Badge></FieldLine><FieldLine label="风险"><Badge className={badgeClass("risk", order.risk)}>{order.risk}</Badge></FieldLine><FieldLine label="原交期" value={order.deliveryDate} /><FieldLine label="预计交货"><DelayBadge delay={order.delay} /></FieldLine><FieldLine label="物料" value={order.materialStatus} /><FieldLine label="模具" value={order.moldStatus} /></div>{active && <div className="mt-5 rounded-3xl border bg-slate-50/80 p-4"><p className="font-semibold text-slate-900">当前环节：{active.name}</p><p className="mt-1 text-sm text-slate-500">部门：{active.department} · 计划：{active.plannedStart} → {active.plannedEnd}</p><p className="mt-2"><Badge className={badgeClass("status", active.status)}>{active.status}</Badge></p>{active.exceptionNote && <p className="mt-3 rounded-2xl bg-red-50 px-3 py-2 text-sm text-red-700">{active.exceptionNote}</p>}</div>}{order.currentIssue && <p className="mt-4 rounded-2xl bg-amber-50 px-3 py-2 text-sm text-amber-700">{order.currentIssue}</p>}<div className="mt-5 max-h-48 overflow-auto rounded-2xl border"><table className="w-full text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">环节</th><th>部门</th><th>计划</th><th>状态</th></tr></thead><tbody>{tasks.map((task) => <tr key={task.id} className="border-t"><td className="p-3 font-medium">{task.name}</td><td>{task.department}</td><td>{task.plannedStart} → {task.plannedEnd}</td><td><Badge className={badgeClass("status", task.status)}>{task.status}</Badge></td></tr>)}</tbody></table></div></div></div>;
}
function TaskGrid({ tasks, orderMap = {}, onTaskStatus, onTaskException, onResolveTaskException, relaxed = false, workerMode = false }) {
  if (!tasks.length) return <Empty text="暂无任务" />;
  const gridClass = relaxed ? "grid gap-3 sm:gap-4 md:grid-cols-2 xl:grid-cols-3 2xl:grid-cols-4" : "grid gap-3 md:grid-cols-2 lg:grid-cols-4";
  return <div className={gridClass}>{tasks.map((task) => { const order = orderMap[task.orderId]; return <div key={task.id} className={`${relaxed ? "min-h-[168px] p-4 sm:p-5" : "p-4"} rounded-2xl border shadow-sm`} style={cardStyle(task.orderNo)}><div className="flex items-start justify-between gap-2"><div><p className="font-semibold">{task.name}</p><p className="text-sm text-slate-500"><OrderDot orderNo={task.orderNo} small />{task.orderNo}{order?.model ? ` · ${order.model}` : ""}</p></div><Badge className={badgeClass("status", task.status)}>{task.status}</Badge></div><p className="mt-3 text-sm">负责部门：{task.department}</p><p className="mt-1 text-sm text-slate-500">计划：{task.plannedStart} → {task.plannedEnd}</p>{task.actualStart && <p className="mt-1 text-xs text-slate-400">实际开始：{task.actualStart}</p>}{task.actualEnd && <p className="mt-1 text-xs text-slate-400">实际完成：{task.actualEnd}</p>}{task.exceptionNote && <p className="mt-2 rounded-xl bg-red-50 p-2 text-xs text-red-700">异常：{task.exceptionNote}</p>}{onTaskStatus && <div className="mt-4 grid gap-2 sm:flex sm:flex-wrap">{task.status === "未开始" && <Button size="sm" variant="outline" onClick={() => onTaskStatus(task.orderId, task.id, "进行中", { actualStart: todayISO() })}>开始</Button>}{task.status === "进行中" && <Button size="sm" variant="outline" onClick={() => onTaskStatus(task.orderId, task.id, "暂停")}>暂停</Button>}{task.status === "暂停" && <Button size="sm" variant="outline" onClick={() => onTaskStatus(task.orderId, task.id, "进行中")}>继续</Button>}{["进行中", "暂停"].includes(task.status) && <Button size="sm" onClick={() => onTaskStatus(task.orderId, task.id, "已完成", { actualEnd: todayISO() })}>完成</Button>}{task.status !== "已完成" && task.status !== "异常" && <Button size="sm" variant="outline" onClick={() => onTaskException(order, task)}>上报异常</Button>}{!workerMode && task.status === "异常" && <Button size="sm" onClick={() => onResolveTaskException(task.orderId, task.id)}>异常已解决，恢复生产</Button>}</div>}</div>; })}</div>;
}
function Materials({ materials, canEdit, canDelete = false, setMaterials, inventoryLogs, onAddMaterial, onReceive, onAdjustMaterial, onDeleteMaterial, onLog }) {
  const [materialDraft, setMaterialDraft] = useState({ sku: "", category: "脚套", name: "脚套", spec: "", unit: "个", stock: 0, reserved: 0, safety: 1000, purchaseDays: 3, supplier: "", location: "" });
  const [receipt, setReceipt] = useState({ materialId: materials[0]?.id || "", quantity: 1000, operator: "仓库", note: "" });
  const [materialQuery, setMaterialQuery] = useState("");
  const [adjustDraft, setAdjustDraft] = useState(null);
  const totalStock = materials.reduce((sum, item) => sum + Number(item.stock || 0), 0);
  const totalReserved = materials.reduce((sum, item) => sum + Number(item.reserved || 0), 0);
  const lowCount = materials.filter((item) => materialStatus(item) !== "齐套").length;
  const filteredMaterials = useMemo(() => materials.filter((item) => matchesQuery([
    item.sku,
    item.category,
    item.name,
    item.spec,
    item.supplier,
    item.location,
    item.purchaseDays,
    item.status,
    materialStatus(item),
  ], materialQuery)), [materials, materialQuery]);
  const filteredInventoryLogs = useMemo(() => inventoryLogs.filter((item) => matchesQuery([
    item.createdAt,
    item.type,
    item.materialName,
    item.sku,
    item.operator,
    item.note,
  ], materialQuery)), [inventoryLogs, materialQuery]);

  function submitMaterial() {
    if (!materialDraft.name || !materialDraft.spec) return;
    onAddMaterial(materialDraft);
    setMaterialDraft({ sku: "", category: "脚套", name: "脚套", spec: "", unit: "个", stock: 0, reserved: 0, safety: 1000, purchaseDays: 3, supplier: "", location: "" });
  }
  function submitReceipt() {
    onReceive(receipt);
    setReceipt((prev) => ({ ...prev, quantity: 1000, note: "" }));
  }
  function importMaterials(items) {
    const result = mergeMaterials(materials, items);
    setMaterials(result.items);
    onLog?.("Excel导入配件", "物料配件", "materials-import", `新增${result.added}，更新${result.updated}`, null, { added: result.added, updated: result.updated, count: items.length });
    return result;
  }
  function exportMaterials() {
    exportExcelFile("配件库存数据.xlsx", [{ name: "配件库存", rows: normalizeMaterials(materials).map((item) => ({
      SKU编码: item.sku,
      配件类别: item.category,
      配件名称: item.name,
      规格型号: item.spec,
      单位: item.unit,
      库存: item.stock,
      预占: item.reserved,
      安全库存: item.safety,
      到货周期: item.purchaseDays,
      供应商: item.supplier,
      库位: item.location,
      预计到货: item.expectedArrival,
      状态: materialStatus(item),
    })) }]);
  }
  function openAdjustMaterial(item) {
    setAdjustDraft({
      materialId: item.id,
      category: item.category,
      name: item.name,
      spec: item.spec,
      sku: item.sku,
      unit: item.unit,
      stock: item.stock,
      originalStock: item.stock,
      reserved: item.reserved,
      safety: item.safety,
      purchaseDays: item.purchaseDays,
      supplier: item.supplier,
      location: item.location,
      expectedArrival: item.expectedArrival || "",
      status: item.status || materialStatus(item),
      type: "盘点修正",
      operator: "",
      note: "",
    });
  }
  function saveAdjustMaterial() {
    if (!adjustDraft) return;
    onAdjustMaterial?.(adjustDraft);
    setAdjustDraft(null);
  }
  function deleteMaterial(item) {
    const warning = Number(item.reserved || 0) > 0 ? `\n\n注意：当前还有 ${item.reserved}${item.unit} 预占，删除后配件资料会从库存台账移除。` : "";
    if (window.confirm(`确定删除配件「${item.name} · ${item.spec}」吗？${warning}`)) onDeleteMaterial?.(item.id);
  }

  return <div className="space-y-5"><Panel title="库存总览"><div className="grid grid-cols-2 gap-3 md:grid-cols-4 md:gap-4"><StatCard title="配件SKU" value={materials.length} /><StatCard title="现存总量" value={totalStock} /><StatCard title="已预占" value={totalReserved} warn /><StatCard title="异常SKU" value={lowCount} danger={lowCount > 0} /></div></Panel><div className="rounded-2xl bg-white p-4 shadow-sm"><div className="flex flex-col gap-2 sm:flex-row sm:items-center">{canEdit && <ExcelImportBox title="配件Excel工具" hint="导入前会先预览；也可以从这里导出模板或导出现有配件库存。" columns={[{ key: "sku", label: "SKU" }, { key: "name", label: "配件" }, { key: "spec", label: "规格" }, { key: "stock", label: "库存" }, { key: "safety", label: "安全库存" }, { key: "purchaseDays", label: "到货周期", render: (item) => `${item.purchaseDays}天` }, { key: "supplier", label: "供应商" }]} parseRows={parseMaterialRows} onConfirm={importMaterials} onExportTemplate={exportMaterialTemplate} onExportData={exportMaterials} />}<input value={materialQuery} onChange={(event) => setMaterialQuery(event.target.value)} placeholder="搜索配件、规格、SKU、供应商、库位、库存流水..." className="w-full rounded-xl border bg-white px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm md:w-[520px]" /></div></div>{canEdit && <div className="grid gap-5 xl:grid-cols-2"><Panel title="新增配件 / 型号"><div className="grid gap-3 md:grid-cols-2"><FormInput label="配件类别" value={materialDraft.category} onChange={(value) => setMaterialDraft({ ...materialDraft, category: value, name: value })} /><FormInput label="配件名称" value={materialDraft.name} onChange={(value) => setMaterialDraft({ ...materialDraft, name: value })} /><FormInput label="规格型号" value={materialDraft.spec} onChange={(value) => setMaterialDraft({ ...materialDraft, spec: value })} /><FormInput label="SKU编码" value={materialDraft.sku} onChange={(value) => setMaterialDraft({ ...materialDraft, sku: value })} /><FormInput label="单位" value={materialDraft.unit} onChange={(value) => setMaterialDraft({ ...materialDraft, unit: value })} /><FormInput label="初始库存" type="number" value={materialDraft.stock} onChange={(value) => setMaterialDraft({ ...materialDraft, stock: value })} /><FormInput label="安全库存" type="number" value={materialDraft.safety} onChange={(value) => setMaterialDraft({ ...materialDraft, safety: value })} /><FormInput label="默认到货周期/天" type="number" value={materialDraft.purchaseDays} onChange={(value) => setMaterialDraft({ ...materialDraft, purchaseDays: value })} /><FormInput label="供应商" value={materialDraft.supplier} onChange={(value) => setMaterialDraft({ ...materialDraft, supplier: value })} /><FormInput label="库位" value={materialDraft.location} onChange={(value) => setMaterialDraft({ ...materialDraft, location: value })} /></div><div className="mt-4"><Button onClick={submitMaterial} className="w-full sm:w-auto">添加到库存</Button></div></Panel><Panel title="配件入库"><div className="grid gap-3 md:grid-cols-2"><MaterialSelect label="入库配件" materials={materials} value={receipt.materialId} onChange={(value) => setReceipt({ ...receipt, materialId: value })} /><FormInput label="入库数量" type="number" value={receipt.quantity} onChange={(value) => setReceipt({ ...receipt, quantity: value })} /><FormInput label="经办人" value={receipt.operator} onChange={(value) => setReceipt({ ...receipt, operator: value })} /><FormInput label="备注" value={receipt.note} onChange={(value) => setReceipt({ ...receipt, note: value })} /></div><div className="mt-4"><Button onClick={submitReceipt} className="w-full sm:w-auto">确认入库</Button></div></Panel></div>}<Panel title="库存台账"><div className="space-y-3 lg:hidden">{filteredMaterials.map((item) => <MaterialCard key={item.id} item={item} canEdit={canEdit} canDelete={canDelete} onAdjust={openAdjustMaterial} onDelete={deleteMaterial} />)}</div><div className="hidden overflow-auto rounded-2xl border bg-white lg:block"><table className="w-full min-w-[1320px] text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">配件</th><th>SKU</th><th>类别</th><th>规格型号</th><th>现存</th><th>预占</th><th>可用</th><th>安全库存</th><th>到货周期</th><th>供应商</th><th>库位</th><th>预计到货</th><th>状态</th>{canEdit && <th>操作</th>}</tr></thead><tbody>{filteredMaterials.map((item) => <tr key={item.id} className="border-t"><td className="p-3 font-medium">{item.name}</td><td>{item.sku}</td><td>{item.category}</td><td>{item.spec}</td><td>{item.stock}{item.unit}</td><td>{item.reserved}{item.unit}</td><td className={materialAvailable(item) < 0 ? "font-semibold text-red-700" : ""}>{materialAvailable(item)}{item.unit}</td><td>{item.safety}{item.unit}</td><td>{item.purchaseDays}天</td><td>{item.supplier}</td><td>{item.location}</td><td>{item.expectedArrival || "-"}</td><td><Badge className={badgeClass("status", materialStatus(item))}>{materialStatus(item)}</Badge></td>{canEdit && <td className="space-x-2 whitespace-nowrap"><Button size="sm" variant="outline" onClick={() => openAdjustMaterial(item)}>编辑</Button>{canDelete && <Button size="sm" variant="outline" onClick={() => deleteMaterial(item)}>删除</Button>}</td>}</tr>)}</tbody></table></div></Panel>{adjustDraft && <MaterialAdjustModal draft={adjustDraft} setDraft={setAdjustDraft} onClose={() => setAdjustDraft(null)} onSave={saveAdjustMaterial} />}<Panel title="库存流水"><div className="space-y-3 lg:hidden">{filteredInventoryLogs.slice(0, 20).map((item) => <InventoryLogCard key={item.id} item={item} />)}</div><div className="hidden overflow-auto rounded-2xl border bg-white lg:block"><table className="w-full min-w-[920px] text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">时间</th><th>类型</th><th>配件</th><th>SKU</th><th>数量</th><th>经办人</th><th>备注</th></tr></thead><tbody>{filteredInventoryLogs.slice(0, 20).map((item) => <tr key={item.id} className="border-t"><td className="p-3">{item.createdAt}</td><td><Badge className={item.type === "入库" ? "bg-emerald-100 text-emerald-700 border-emerald-200" : "bg-blue-100 text-blue-700 border-blue-200"}>{item.type}</Badge></td><td>{item.materialName}</td><td>{item.sku}</td><td className={Number(item.quantity) < 0 ? "text-blue-700" : "text-emerald-700"}>{item.quantity}</td><td>{item.operator}</td><td>{item.note}</td></tr>)}</tbody></table></div></Panel></div>;
}
function MaterialCard({ item, canEdit = false, canDelete = false, onAdjust, onDelete }) {
  return <div className="rounded-2xl border bg-white p-4 shadow-sm"><div className="flex items-start justify-between gap-3"><div><p className="font-semibold">{item.name} · {item.spec}</p><p className="mt-1 text-xs text-slate-500">{item.sku}</p></div><div className="grid gap-2 justify-items-end"><Badge className={badgeClass("status", materialStatus(item))}>{materialStatus(item)}</Badge>{canEdit && <Button size="sm" variant="outline" onClick={() => onAdjust?.(item)}>编辑</Button>}{canDelete && <Button size="sm" variant="outline" onClick={() => onDelete?.(item)}>删除</Button>}</div></div><div className="mt-4 grid grid-cols-2 gap-3"><FieldLine label="类别" value={item.category} /><FieldLine label="单位" value={item.unit} /><FieldLine label="现存" value={`${item.stock}${item.unit}`} /><FieldLine label="预占" value={`${item.reserved}${item.unit}`} /><FieldLine label="可用"><span className={materialAvailable(item) < 0 ? "text-red-700" : ""}>{materialAvailable(item)}{item.unit}</span></FieldLine><FieldLine label="安全库存" value={`${item.safety}${item.unit}`} /><FieldLine label="到货周期" value={`${item.purchaseDays}天`} /><FieldLine label="供应商" value={item.supplier} /><FieldLine label="库位" value={item.location} /></div>{item.expectedArrival && <p className="mt-3 text-sm text-slate-500">预计到货：{item.expectedArrival}</p>}</div>;
}
function MaterialAdjustModal({ draft, setDraft, onClose, onSave }) {
  const delta = Number(draft.stock || 0) - Number(draft.originalStock ?? draft.stock ?? 0);
  return <div className="fixed inset-0 z-[999] flex items-center justify-center bg-slate-950/35 p-3 backdrop-blur-sm"><div className="w-full max-w-3xl rounded-3xl bg-white shadow-2xl"><div className="flex items-start justify-between border-b px-5 py-4"><div><h3 className="font-semibold text-slate-950">编辑配件资料</h3><p className="mt-1 text-sm text-slate-500">{draft.name} · {draft.spec} · {draft.sku}</p></div><button type="button" onClick={onClose} className="rounded-full px-3 py-1 text-xl leading-none hover:bg-slate-100">×</button></div><div className="max-h-[70vh] overflow-y-auto p-5"><div className="grid gap-3 md:grid-cols-3"><FormInput label="配件类别" value={draft.category} onChange={(value) => setDraft({ ...draft, category: value })} /><FormInput label="配件名称" value={draft.name} onChange={(value) => setDraft({ ...draft, name: value })} /><FormInput label="规格型号" value={draft.spec} onChange={(value) => setDraft({ ...draft, spec: value })} /><FormInput label="SKU编码" value={draft.sku} onChange={(value) => setDraft({ ...draft, sku: value })} /><FormInput label="单位" value={draft.unit} onChange={(value) => setDraft({ ...draft, unit: value })} /><FormInput label="现存库存" type="number" value={draft.stock} onChange={(value) => setDraft({ ...draft, stock: value })} /><FormInput label="预占数量" type="number" value={draft.reserved} onChange={(value) => setDraft({ ...draft, reserved: value })} /><FormInput label="安全库存" type="number" value={draft.safety} onChange={(value) => setDraft({ ...draft, safety: value })} /><FormInput label="到货周期/天" type="number" value={draft.purchaseDays} onChange={(value) => setDraft({ ...draft, purchaseDays: value })} /><FormInput label="预计到货" type="date" value={draft.expectedArrival} onChange={(value) => setDraft({ ...draft, expectedArrival: value })} /><SelectInput label="调整类型" value={draft.type} options={["资料修改", "盘点修正", "损耗", "补录", "退料", "报废", "其他"]} onChange={(value) => setDraft({ ...draft, type: value })} /><FormInput label="供应商" value={draft.supplier} onChange={(value) => setDraft({ ...draft, supplier: value })} /><FormInput label="库位" value={draft.location} onChange={(value) => setDraft({ ...draft, location: value })} /><FormInput label="经办人" value={draft.operator} onChange={(value) => setDraft({ ...draft, operator: value })} /><div className="md:col-span-3"><TextArea label="备注" value={draft.note} onChange={(value) => setDraft({ ...draft, note: value })} placeholder="例如：修改规格、盘点修正、生产损耗、非订单领用等" /></div></div><p className={`mt-4 text-sm ${delta < 0 ? "text-red-600" : delta > 0 ? "text-emerald-600" : "text-slate-500"}`}>库存变化：{delta > 0 ? "+" : ""}{delta}{draft.unit}</p></div><div className="grid grid-cols-2 gap-2 border-t px-5 py-4"><Button variant="outline" onClick={onClose}>取消</Button><Button onClick={onSave}>保存修改</Button></div></div></div>;
}
function InventoryLogCard({ item }) {
  return <div className="rounded-2xl border bg-white p-4 shadow-sm"><div className="flex items-start justify-between gap-3"><div><p className="font-semibold">{item.materialName}</p><p className="mt-1 text-xs text-slate-500">{item.createdAt}</p></div><Badge className={item.type === "入库" ? "bg-emerald-100 text-emerald-700 border-emerald-200" : "bg-blue-100 text-blue-700 border-blue-200"}>{item.type}</Badge></div><div className="mt-4 grid grid-cols-2 gap-3"><FieldLine label="SKU" value={item.sku} /><FieldLine label="数量"><span className={Number(item.quantity) < 0 ? "text-blue-700" : "text-emerald-700"}>{item.quantity}</span></FieldLine><FieldLine label="经办人" value={item.operator} /><FieldLine label="备注" value={item.note || "-"} /></div></div>;
}
function Molds({ molds, canEdit, setMolds, onLog }) {
  const [query, setQuery] = useState("");
  const [draft, setDraft] = useState(() => newMold());
  const [editingId, setEditingId] = useState("");
  const [editDraft, setEditDraft] = useState(null);
  const normalized = useMemo(() => normalizeMolds(molds), [molds]);
  const brandSuggestions = useMemo(() => [...new Set(normalized.flatMap((item) => item.relations.map((rel) => rel.brand).filter(Boolean)))].sort((a, b) => a.localeCompare(b, "zh-Hans-CN")), [normalized]);
  const filtered = useMemo(() => {
    if (!query.trim()) return normalized;
    return normalized.filter((item) => matchesQuery([
      item.moldNo,
      item.moldFactory,
      item.status,
      item.location,
      item.repairDue,
      item.relations.map((rel) => [rel.factoryModel, rel.brand, rel.orderModel]),
    ], query));
  }, [normalized, query]);
  function addMold() {
    const hasRelation = (draft.relations || []).some((rel) => rel.factoryModel.trim() || rel.brand.trim() || rel.orderModel.trim());
    if (!draft.moldNo.trim() && !hasRelation) return;
    const mold = normalizeMold(draft);
    setMolds((prev) => [normalizeMold({ ...mold, id: uid(), moldNo: mold.moldNo || `MJ-${String(prev.length + 1).padStart(3, "0")}` }), ...normalizeMolds(prev)]);
    setDraft(newMold());
  }
  function importMolds(items) {
    const result = mergeMolds(molds, items);
    setMolds(result.items);
    onLog?.("Excel导入模具", "模具管理", "molds-import", `新增${result.added}，更新${result.updated}`, null, { added: result.added, updated: result.updated, count: items.length });
    return result;
  }
  function exportMolds() {
    exportExcelFile("模具数据.xlsx", [{ name: "模具数据", rows: normalized.flatMap((item) => item.relations.map((rel) => ({
      模具编号: item.moldNo,
      模具厂: item.moldFactory,
      状态: item.status,
      位置: item.location,
      维修期限: item.repairDue,
      本厂型号: rel.factoryModel,
      品牌: rel.brand,
      客户型号: rel.orderModel,
    }))) }]);
  }
  function startEdit(mold) {
    const normalizedMold = normalizeMold(mold);
    setEditingId(normalizedMold.id);
    setEditDraft({ ...normalizedMold, relations: normalizedMold.relations.map((rel) => ({ ...rel })) });
  }
  function saveEdit() {
    if (!editDraft) return;
    const before = normalizeMolds(molds).find((item) => item.id === editDraft.id);
    setMolds((prev) => normalizeMolds(prev).map((item) => item.id === editDraft.id ? normalizeMold(editDraft) : item));
    onLog?.("编辑模具", "模具管理", editDraft.id, editDraft.moldNo, before, normalizeMold(editDraft));
    setEditingId("");
    setEditDraft(null);
  }
  return <div className="space-y-5"><Panel title="模具管理"><div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center">{canEdit && <ExcelImportBox title="模具Excel工具" hint="导入前会先预览；同一模具编号的多行会自动合并为多组本厂型号与客户型号。" columns={[{ key: "moldNo", label: "模具编号" }, { key: "moldFactory", label: "模具厂" }, { key: "status", label: "状态" }, { key: "location", label: "位置" }, { key: "relations", label: "型号关系", render: (item) => item.relations.map((rel) => `${rel.factoryModel || "-"} -> ${rel.brand ? `${rel.brand} —— ` : ""}${rel.orderModel || "-"}`).join("；") }]} parseRows={parseMoldRows} onConfirm={importMolds} onExportTemplate={exportMoldTemplate} onExportData={exportMolds} />}<input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="搜索模具编号、本厂型号、模具厂、品牌、客户型号..." className="w-full rounded-xl border bg-white px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm md:w-[460px]" /></div>{canEdit && <div className="mb-5 rounded-2xl border bg-slate-50 p-4"><h3 className="font-semibold">新增模具</h3><MoldForm mold={draft} setMold={setDraft} brandSuggestions={brandSuggestions} /><div className="mt-4"><Button onClick={addMold} className="w-full sm:w-auto">添加模具</Button></div></div>}<div className="space-y-3">{filtered.map((mold) => editingId === mold.id && editDraft ? <div key={mold.id} className="rounded-2xl border bg-white p-4 shadow-sm"><MoldForm mold={editDraft} setMold={setEditDraft} brandSuggestions={brandSuggestions} /><div className="mt-4 grid grid-cols-2 gap-2 sm:flex"><Button onClick={saveEdit}>保存</Button><Button variant="outline" onClick={() => { setEditingId(""); setEditDraft(null); }}>取消</Button></div></div> : <MoldCard key={mold.id} mold={mold} canEdit={canEdit} onEdit={() => startEdit(mold)} />)}</div></Panel></div>;
}
function MoldForm({ mold, setMold, brandSuggestions = [] }) {
  const relations = Array.isArray(mold.relations) && mold.relations.length ? mold.relations : [{ id: uid(), factoryModel: "", brand: "", orderModel: "" }];
  function updateRelation(index, patch) {
    setMold((prev) => {
      const next = [...relations];
      next[index] = { ...next[index], ...patch };
      return { ...prev, relations: next };
    });
  }
  function addRelation() {
    setMold((prev) => ({ ...prev, relations: [...relations, { id: uid(), factoryModel: "", brand: "", orderModel: "" }] }));
  }
  function removeRelation(index) {
    setMold((prev) => ({ ...prev, relations: relations.filter((_, i) => i !== index).length ? relations.filter((_, i) => i !== index) : [{ id: uid(), factoryModel: "", brand: "", orderModel: "" }] }));
  }
  return <div className="mt-3 space-y-4"><div className="grid gap-3 md:grid-cols-2 xl:grid-cols-5"><FormInput label="模具编号" value={mold.moldNo} onChange={(value) => setMold((prev) => ({ ...prev, moldNo: value }))} /><FormInput label="模具厂" value={mold.moldFactory || ""} onChange={(value) => setMold((prev) => ({ ...prev, moldFactory: value }))} /><SelectInput label="状态" value={mold.status} options={["可用", "维修中", "损坏", "待检查"]} onChange={(value) => setMold((prev) => ({ ...prev, status: value }))} /><FormInput label="位置" value={mold.location} onChange={(value) => setMold((prev) => ({ ...prev, location: value }))} /><FormInput label="维修期限" type="date" value={mold.repairDue} onChange={(value) => setMold((prev) => ({ ...prev, repairDue: value }))} /></div><div className="rounded-2xl border bg-white p-3"><div className="mb-3 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between"><h4 className="font-semibold">本厂型号 / 客户型号明细</h4><Button size="sm" variant="outline" onClick={addRelation}>增加型号关系</Button></div><div className="space-y-3">{relations.map((rel, index) => <div key={rel.id || index} className="grid gap-3 md:grid-cols-[1fr_1fr_1fr_80px] md:items-end"><FormInput label="本厂型号" value={rel.factoryModel || ""} onChange={(value) => updateRelation(index, { factoryModel: value })} /><BrandSuggestInput label="品牌" value={rel.brand} suggestions={brandSuggestions} onChange={(value) => updateRelation(index, { brand: value })} /><FormInput label="客户型号" value={rel.orderModel} onChange={(value) => updateRelation(index, { orderModel: value })} /><Button size="sm" variant="outline" onClick={() => removeRelation(index)}>删除</Button></div>)}</div></div></div>;
}
function BrandSuggestInput({ label, value, onChange, suggestions }) {
  const [open, setOpen] = useState(false);
  const matches = useMemo(() => {
    const unique = [...new Set((suggestions || []).filter(Boolean))];
    const ranked = unique.map((brand) => ({ brand, rank: rankBrandSuggestion(brand, value) })).filter((item) => item.rank < 99);
    if (!String(value || "").trim()) return unique.slice(0, 8).map((brand) => ({ brand, rank: 10 }));
    return ranked.sort((a, b) => a.rank - b.rank || a.brand.localeCompare(b.brand, "zh-Hans-CN")).slice(0, 8);
  }, [suggestions, value]);
  return <label className="relative space-y-1 text-sm"><span className="font-medium text-slate-600">{label}</span><input value={value} onFocus={() => setOpen(true)} onBlur={() => setTimeout(() => setOpen(false), 120)} onChange={(event) => { onChange(event.target.value); setOpen(true); }} className="w-full rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm" />{open && matches.length > 0 && <div className="absolute left-0 right-0 top-full z-30 mt-1 max-h-56 overflow-auto rounded-xl border bg-white p-1 shadow-lg">{matches.map(({ brand }) => <button key={brand} type="button" onMouseDown={(event) => { event.preventDefault(); onChange(brand); setOpen(false); }} className="block w-full rounded-lg px-3 py-2 text-left text-sm hover:bg-slate-100">{brand}</button>)}</div>}</label>;
}
function MoldCard({ mold, canEdit, onEdit }) {
  const item = normalizeMold(mold);
  const factoryModels = [...new Set(item.relations.map((rel) => rel.factoryModel).filter(Boolean))];
  const customerModels = item.relations.map((rel) => `${rel.brand || "-"} —— ${rel.orderModel || "-"}`);
  return <div className="rounded-2xl border bg-white p-4 shadow-sm"><div className="flex flex-col justify-between gap-3 md:flex-row md:items-start"><div><div className="flex flex-wrap items-center gap-2"><p className="font-semibold">{item.moldNo}</p><Badge className={badgeClass("status", item.status)}>{item.status}</Badge></div><p className="mt-1 text-sm text-slate-500">模具厂：{item.moldFactory || "-"}</p><p className="mt-1 text-sm text-slate-500">位置：{item.location || "-"} · 维修期限：{item.repairDue || "-"}</p></div>{canEdit && <Button size="sm" variant="outline" onClick={onEdit}>编辑</Button>}</div><div className="mt-4 grid gap-3 md:grid-cols-2"><div className="rounded-xl border bg-slate-50 px-3 py-2 text-sm"><p className="mb-2 font-semibold text-slate-600">本厂型号</p><div className="flex flex-wrap gap-2">{(factoryModels.length ? factoryModels : ["-"]).map((model) => <span key={model} className="rounded-full bg-white px-3 py-1 text-slate-900 shadow-sm">{model}</span>)}</div></div><div className="rounded-xl border bg-slate-50 px-3 py-2 text-sm"><p className="mb-2 font-semibold text-slate-600">客户型号</p><div className="flex flex-wrap gap-2">{customerModels.map((model, index) => <span key={`${model}-${index}`} className="rounded-full bg-white px-3 py-1 text-slate-900 shadow-sm">{model}</span>)}</div></div></div></div>;
}
function Exceptions({ exceptions, canEdit, setExceptions, onResolveTaskException, onLog }) {
  const [scope, setScope] = useState("current");
  const currentExceptions = useMemo(() => sortExceptions(exceptions.filter((item) => !isArchivedException(item))), [exceptions]);
  const pendingExceptions = useMemo(() => sortExceptions(exceptions.filter((item) => item.status !== "已解决")), [exceptions]);
  const resolvedExceptions = useMemo(() => sortExceptions(exceptions.filter((item) => item.status === "已解决" && !isArchivedException(item))), [exceptions]);
  const archivedExceptions = useMemo(() => sortExceptions(exceptions.filter(isArchivedException)), [exceptions]);
  const visibleExceptions = scope === "pending" ? pendingExceptions : scope === "resolved" ? resolvedExceptions : scope === "archived" ? archivedExceptions : scope === "all" ? sortExceptions(exceptions) : currentExceptions;
  const scopes = [
    { key: "current", label: "当前异常", count: currentExceptions.length },
    { key: "pending", label: "待处理", count: pendingExceptions.length },
    { key: "resolved", label: "近期已解决", count: resolvedExceptions.length },
    { key: "archived", label: "历史归档", count: archivedExceptions.length },
    { key: "all", label: "全部", count: exceptions.length },
  ];
  function markResolved(item) {
    const next = { ...item, status: "已解决", resolvedAt: new Date().toLocaleString() };
    setExceptions((prev) => prev.map((x) => x.id === item.id ? next : x));
    onLog?.("解决异常并恢复生产", "异常处理", item.id, `${item.orderNo} · ${item.type}`, item, next);
  }
  return <Panel title="异常处理"><div className="mb-3 flex flex-col gap-2 sm:mb-4 sm:flex-row sm:items-center sm:justify-between"><div className="flex max-w-full overflow-x-auto rounded-full border border-slate-200 bg-white p-1 shadow-sm">{scopes.map((item) => <button key={item.key} type="button" onClick={() => setScope(item.key)} className={`whitespace-nowrap rounded-full px-3 py-1.5 text-xs font-medium transition sm:px-4 sm:text-sm ${scope === item.key ? "bg-slate-950 text-white shadow" : "text-slate-500 hover:bg-slate-50"}`}>{item.label} {item.count}</button>)}</div><p className="text-xs text-slate-400">已解决异常在当前异常中保留30天，之后进入历史归档。</p></div><div className="space-y-3">{!visibleExceptions.length && <Empty text="当前筛选下没有异常记录" />}{visibleExceptions.map((item) => <div key={item.id} className="flex flex-col justify-between gap-3 rounded-2xl border bg-white p-4 md:flex-row md:items-center"><div><p className="font-semibold">{item.orderNo} · {item.type}</p><p className="mt-1 text-sm text-slate-500">{item.desc}</p><p className="mt-1 text-xs text-slate-400">负责人：{item.owner} · {item.createdAt}</p>{item.resolvedAt && <p className="mt-1 text-xs text-emerald-600">解决时间：{item.resolvedAt}</p>}</div><div className="grid gap-2 sm:flex sm:items-center"><Badge className={badgeClass("status", item.status)}>{item.status}</Badge>{canEdit && item.status !== "已解决" && (item.orderId && item.taskId ? <Button size="sm" onClick={() => onResolveTaskException(item.orderId, item.taskId)}>解决并恢复生产</Button> : <Button size="sm" onClick={() => markResolved(item)}>标记解决</Button>)}</div></div>)}</div></Panel>;
}
function Reminders({ reminders }) {
  const [reminderQuery, setReminderQuery] = useState("");
  const filtered = useMemo(() => reminders.filter((item) => matchesQuery([item.level, item.title, item.desc, item.owner], reminderQuery)), [reminders, reminderQuery]);
  return <Panel title="提醒中心"><div className="mb-4"><input value={reminderQuery} onChange={(event) => setReminderQuery(event.target.value)} placeholder="搜索提醒、负责人、风险原因..." className="w-full rounded-xl border bg-white px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm md:w-[420px]" /></div><ReminderList reminders={filtered} /></Panel>;
}
function ReminderList({ reminders, compact = false }) {
  if (!reminders.length) return <Empty text="暂无提醒" />;
  return <div className={`grid gap-3 ${compact ? "grid-cols-1" : "md:grid-cols-2"}`}>{reminders.map((item) => <div key={item.id} className="rounded-2xl border bg-white p-4"><p className="font-semibold">{item.level === "高风险" ? "🚨" : "🔔"} {item.title}</p><p className="mt-1 text-sm text-slate-500">{item.desc}</p><p className="mt-1 text-xs text-slate-400">负责人：{item.owner}</p></div>)}</div>;
}
function ProcessSettings({ templates, canEdit, setTemplates, onLog }) {
  function updateTemplate(index, field, value) {
    const before = clonePlan(templates);
    setTemplates((prev) => { const next = clonePlan(prev); next[index] = { ...next[index], [field]: ["days", "remindHours"].includes(field) ? Number(value || 1) : value }; return next; });
    onLog?.("修改流程模板", "环节设置", templates[index]?.id || String(index), templates[index]?.name || "流程模板", before, { index, field, value });
  }
  function addTemplate(index = clonePlan(templates).length) {
    const item = newProcess();
    setTemplates((prev) => { const next = clonePlan(prev); next.splice(index, 0, item); return next; });
    onLog?.("修改流程模板", "环节设置", item.id, item.name || "新增环节", templates, { index, item });
  }
  function removeTemplate(index) {
    const before = clonePlan(templates);
    setTemplates((prev) => clonePlan(prev).filter((_, i) => i !== index));
    onLog?.("修改流程模板", "环节设置", templates[index]?.id || String(index), templates[index]?.name || "流程模板", before, before.filter((_, i) => i !== index));
  }
  function moveTemplate(index, direction) {
    const before = clonePlan(templates);
    const to = index + direction;
    if (to < 0 || to >= before.length) return;
    const next = clonePlan(before);
    const [item] = next.splice(index, 1);
    next.splice(to, 0, item);
    setTemplates(next);
    onLog?.("修改流程模板", "环节设置", item.id, item.name || "调整顺序", before, next);
  }
  return <Panel title="固定环节时限设置"><p className="mb-4 text-sm text-slate-500">这里设置新订单默认流程；已创建订单保留自己的流程。</p><ProcessPlanEditor readOnly={!canEdit} title="默认生产流程模板" processes={templates} onUpdate={updateTemplate} onAdd={() => addTemplate()} onInsert={addTemplate} onMove={moveTemplate} onRemove={removeTemplate} />{canEdit && <div className="mt-4"><Button variant="outline" onClick={() => { setTemplates(clonePlan(DEFAULT_PROCESS_TEMPLATE)); onLog?.("修改流程模板", "环节设置", "default", "恢复默认模板", templates, DEFAULT_PROCESS_TEMPLATE); }}>恢复默认模板</Button></div>}</Panel>;
}
function OperationLogs({ canReset = false, onReset }) {
  const [filters, setFilters] = useState({ start: "", end: "", user: "", module: "", keyword: "" });
  const [logs, setLogs] = useState([]);
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");
  function loadLogs(nextFilters = filters) {
    const params = new URLSearchParams(Object.entries(nextFilters).filter(([, value]) => value));
    apiJson(`/api/logs?${params.toString()}`).then((payload) => setLogs(payload.logs || [])).catch((err) => setError(err.message));
  }
  useEffect(() => { loadLogs(); }, []);
  async function manualBackup() {
    setMessage("");
    setError("");
    try {
      const payload = await apiJson("/api/backups", { method: "POST", body: "{}" });
      setMessage(`备份完成：${payload.file}`);
      loadLogs();
    } catch (err) {
      setError(err.message);
    }
  }
  function confirmReset() {
    const ok = window.confirm("重置数据会用演示数据覆盖当前订单、库存、模具、异常、库存流水和流程模板。正式生产使用中不建议执行。确定继续吗？");
    if (ok) onReset?.();
  }
  return <div className="space-y-5"><Panel title="系统备份"><div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between"><p className="text-sm text-slate-500">服务启动时每天会自动备份一次，管理员也可以在这里手动备份。</p><Button onClick={manualBackup}>手动备份</Button></div>{message && <p className="mt-3 break-all text-sm text-emerald-700">{message}</p>}{error && <p className="mt-3 text-sm text-red-700">{error}</p>}</Panel>{canReset && <Panel title="演示数据重置"><div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between"><p className="text-sm text-slate-500">这个功能用于测试、培训或演示时快速恢复样例数据。正式使用后不要随意点击，避免覆盖真实订单和库存。</p><Button variant="outline" onClick={confirmReset} className="border-red-200 text-red-700 hover:bg-red-50">重置为演示数据</Button></div></Panel>}<Panel title="操作日志"><div className="grid gap-3 md:grid-cols-6"><FormInput label="开始日期" type="date" value={filters.start} onChange={(value) => setFilters({ ...filters, start: value })} /><FormInput label="结束日期" type="date" value={filters.end} onChange={(value) => setFilters({ ...filters, end: value })} /><FormInput label="用户" value={filters.user} onChange={(value) => setFilters({ ...filters, user: value })} /><SelectInput label="模块" value={filters.module} options={["", "订单管理", "排产计划", "异常处理", "物料配件", "模具管理", "环节设置", "用户管理", "系统设置"]} onChange={(value) => setFilters({ ...filters, module: value })} /><FormInput label="关键词" value={filters.keyword} onChange={(value) => setFilters({ ...filters, keyword: value })} /><label className="flex items-end"><Button onClick={() => loadLogs()} className="w-full">筛选</Button></label></div><div className="mt-4 space-y-3 lg:hidden">{logs.map((item) => <div key={item.id} className="rounded-2xl border bg-white p-4"><div className="flex items-start justify-between gap-3"><p className="font-semibold">{item.action}</p><Badge>{item.module}</Badge></div><p className="mt-1 text-sm text-slate-500">{item.target_name || item.target_id || "-"}</p><p className="mt-1 text-xs text-slate-400">{item.user_name || "-"} · {item.created_at}</p></div>)}</div><div className="mt-4 hidden overflow-auto rounded-2xl border bg-white lg:block"><table className="w-full min-w-[980px] text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr><th className="p-3">时间</th><th>用户</th><th>模块</th><th>动作</th><th>对象</th><th>编号</th></tr></thead><tbody>{logs.map((item) => <tr key={item.id} className="border-t"><td className="p-3">{item.created_at}</td><td>{item.user_name || "-"}</td><td>{item.module}</td><td>{item.action}</td><td>{item.target_name || "-"}</td><td>{item.target_id || "-"}</td></tr>)}</tbody></table></div>{!logs.length && <div className="mt-4"><Empty text="暂无操作日志" /></div>}</Panel></div>;
}
function UserManagement() {
  const [users, setUsers] = useState([]);
  const [draft, setDraft] = useState({ username: "", name: "", role: "viewer", password: "" });
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  function loadUsers() {
    apiJson("/api/users").then((payload) => setUsers(payload.users || [])).catch((err) => setError(err.message));
  }
  useEffect(() => { loadUsers(); }, []);
  async function createUser() {
    setError("");
    setMessage("");
    try {
      await apiJson("/api/users", { method: "POST", body: JSON.stringify(draft) });
      setDraft({ username: "", name: "", role: "viewer", password: "" });
      setMessage("用户已创建");
      loadUsers();
    } catch (err) {
      setError(err.message);
    }
  }
  async function updateUser(user, patch) {
    setError("");
    setMessage("");
    try {
      await apiJson("/api/users/update", { method: "POST", body: JSON.stringify({ ...user, ...patch }) });
      setMessage("用户已更新");
      loadUsers();
    } catch (err) {
      setError(err.message);
    }
  }
  return <div className="space-y-5"><Panel title="新增用户"><div className="grid gap-3 md:grid-cols-5"><FormInput label="账号" value={draft.username} onChange={(value) => setDraft({ ...draft, username: value })} /><FormInput label="姓名" value={draft.name} onChange={(value) => setDraft({ ...draft, name: value })} /><SelectInput label="管理权限" value={draft.role} options={ROLE_OPTIONS} onChange={(value) => setDraft({ ...draft, role: value })} renderOption={roleLabel} /><FormInput label="初始密码" type="password" value={draft.password} onChange={(value) => setDraft({ ...draft, password: value })} /><label className="flex items-end"><Button onClick={createUser} className="w-full">创建用户</Button></label></div><p className="mt-3 text-xs text-slate-500">需要让账号拥有最高管理权限时，选择“系统管理员”。</p>{message && <p className="mt-3 text-sm text-emerald-700">{message}</p>}{error && <p className="mt-3 text-sm text-red-700">{error}</p>}</Panel><Panel title="用户列表"><div className="grid gap-3">{users.map((user) => <UserCard key={user.id} user={user} onUpdate={updateUser} />)}</div></Panel></div>;
}
function UserCard({ user, onUpdate }) {
  const [password, setPassword] = useState("");
  const [edit, setEdit] = useState({ name: user.name, role: user.role, active: user.active });
  useEffect(() => setEdit({ name: user.name, role: user.role, active: user.active }), [user.id, user.name, user.role, user.active]);
  return <div className="rounded-2xl border bg-white p-4"><div className="grid gap-3 md:grid-cols-[1.1fr_1fr_180px_120px_1.1fr_120px_120px] md:items-end"><div><p className="text-xs text-slate-400">账号</p><p className="mt-1 font-semibold">{user.username}</p><p className="mt-1 text-xs text-slate-400">{roleLabel(user.role)}</p></div><FormInput label="姓名" value={edit.name} onChange={(value) => setEdit({ ...edit, name: value })} /><SelectInput label="管理权限" value={edit.role} options={ROLE_OPTIONS} onChange={(value) => setEdit({ ...edit, role: value })} renderOption={roleLabel} /><label className="space-y-1 text-sm"><span className="font-medium text-slate-600">状态</span><select value={edit.active ? "1" : "0"} onChange={(event) => setEdit({ ...edit, active: event.target.value === "1" })} className="w-full rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm"><option value="1">启用</option><option value="0">停用</option></select></label><FormInput label="新密码" type="password" value={password} onChange={setPassword} /><Button variant="outline" onClick={() => onUpdate(user, edit)}>保存权限</Button><Button variant="outline" onClick={() => { if (password) { onUpdate(user, { password }); setPassword(""); } }}>改密码</Button></div><div className="mt-3 flex flex-col gap-2 rounded-2xl bg-slate-50 p-3 text-xs text-slate-500 sm:flex-row sm:items-center sm:justify-between"><span><span className="font-semibold text-slate-700">{roleLabel(edit.role)}</span>：{ROLE_DESCRIPTIONS[edit.role] || "自定义权限"}</span>{edit.role !== "admin" && <Button size="sm" onClick={() => { const next = { ...edit, role: "admin" }; setEdit(next); onUpdate(user, next); }}>授予管理员</Button>}</div></div>;
}
function OrderModal({ draft, setDraft, materials, onClose, onSave, onProcessUpdate }) {
  const isPreOrder = draft.orderType === "预增订单";
  function updateRequirement(index, patch) {
    setDraft((prev) => {
      const list = [...(prev.materialRequirements || [])];
      list[index] = { ...list[index], ...patch };
      return { ...prev, materialRequirements: list };
    });
  }
  function changeRequirementMaterial(index, materialId) {
    const material = materials.find((item) => item.id === materialId);
    if (!material) return;
    updateRequirement(index, { materialId: material.id, sku: material.sku, name: material.name, spec: material.spec, unit: material.unit, purchaseDays: material.purchaseDays });
  }
  function addRequirement() {
    const material = materials[0];
    if (!material) return;
    setDraft((prev) => ({ ...prev, materialRequirements: [...(prev.materialRequirements || []), { id: uid(), materialId: material.id, sku: material.sku, name: material.name, spec: material.spec, unit: material.unit, quantity: Number(prev.quantity || 1), purchaseDays: material.purchaseDays }] }));
  }
  function removeRequirement(index) {
    setDraft((prev) => ({ ...prev, materialRequirements: (prev.materialRequirements || []).filter((_, i) => i !== index) }));
  }
  function insertProcess(index) {
    setDraft((prev) => { const plan = clonePlan(prev.processPlan); plan.splice(index, 0, newProcess()); return { ...prev, processPlan: plan }; });
  }
  function moveProcess(index, direction) {
    setDraft((prev) => {
      const plan = clonePlan(prev.processPlan);
      const to = index + direction;
      if (to < 0 || to >= plan.length) return prev;
      const [item] = plan.splice(index, 1);
      plan.splice(to, 0, item);
      return { ...prev, processPlan: plan };
    });
  }
  function removeProcess(index) {
    setDraft((prev) => ({ ...prev, processPlan: clonePlan(prev.processPlan).filter((_, i) => i !== index) }));
  }

  return <div className="fixed inset-0 z-50 overflow-y-auto bg-black/40 p-0 sm:px-4 sm:py-8"><div className="mx-auto flex min-h-full w-full max-w-5xl items-start justify-center"><div className="min-h-screen w-full bg-white shadow-2xl sm:min-h-0 sm:rounded-3xl"><div className="sticky top-0 z-10 flex items-center justify-between border-b bg-white px-4 py-4 sm:rounded-t-3xl sm:px-6"><h2 className="text-lg font-bold">{isPreOrder ? "新增预增订单" : "新增生产订单"}</h2><button type="button" onClick={onClose} className="rounded-full px-3 py-1 text-xl leading-none hover:bg-slate-100">×</button></div><div className="max-h-[calc(100vh-76px)] overflow-y-auto px-4 py-4 pb-28 sm:max-h-[calc(100vh-150px)] sm:px-6 sm:py-5">{isPreOrder && <div className="mb-4 rounded-2xl border border-violet-200 bg-violet-50 px-4 py-3 text-sm text-violet-700">预增订单只记录客户意向、跟进日期和图片，不进入正式排产，也不会预占库存。</div>}{isPreOrder ? <div className="grid gap-4 md:grid-cols-2"><FormInput label="客户名称" value={draft.customer} onChange={(value) => setDraft({ ...draft, customer: value })} /><FormInput label="跟进提醒日期" type="date" value={draft.followUpDate} onChange={(value) => setDraft({ ...draft, followUpDate: value })} /><div className="md:col-span-2"><TextArea label="意向内容" value={draft.intention} onChange={(value) => setDraft({ ...draft, intention: value })} placeholder="例如：展会客户看中TR-118，可能下3000副黑色，等样品确认后再排单" /></div><div className="md:col-span-2"><TextArea label="备注" value={draft.sourceNote} onChange={(value) => setDraft({ ...draft, sourceNote: value })} placeholder="来源、联系人、展会摊位、沟通记录等" /></div><div className="md:col-span-2"><ImageUploader images={draft.preOrderImages || []} onChange={(images) => setDraft({ ...draft, preOrderImages: images })} /></div></div> : <><div className="grid gap-4 md:grid-cols-2"><FormInput label="客户名称" value={draft.customer} onChange={(value) => setDraft({ ...draft, customer: value })} /><FormInput label="产品型号" value={draft.model} onChange={(value) => setDraft({ ...draft, model: value })} /><FormInput label="颜色要求" value={draft.color} onChange={(value) => setDraft({ ...draft, color: value })} /><FormInput label="数量" type="number" value={draft.quantity} onChange={(value) => setDraft({ ...draft, quantity: value })} /><FormInput label="交货日期" type="date" value={draft.deliveryDate} onChange={(value) => setDraft({ ...draft, deliveryDate: value })} /><SelectInput label="优先级" value={draft.priority} options={["普通", "加急", "重点客户"]} onChange={(value) => setDraft({ ...draft, priority: value })} /><SelectInput label="无配件明细时的物料状态" value={draft.materialStatus} options={["齐套", "缺螺丝", "缺脚套", "缺鼻托", "未确认"]} onChange={(value) => setDraft({ ...draft, materialStatus: value })} /><SelectInput label="模具状态" value={draft.moldStatus} options={["可用", "维修中", "损坏", "待检查"]} onChange={(value) => setDraft({ ...draft, moldStatus: value })} /></div><MaterialRequirementEditor requirements={draft.materialRequirements || []} materials={materials} onAdd={addRequirement} onUpdate={updateRequirement} onMaterialChange={changeRequirementMaterial} onRemove={removeRequirement} /><ProcessPlanEditor title="本订单生产流程与时限" processes={draft.processPlan} onUpdate={onProcessUpdate} onAdd={() => insertProcess(clonePlan(draft.processPlan).length)} onInsert={insertProcess} onMove={moveProcess} onRemove={removeProcess} /></>}</div><div className="fixed inset-x-0 bottom-0 z-20 grid grid-cols-2 gap-2 border-t bg-white px-4 py-3 sm:sticky sm:flex sm:justify-end sm:rounded-b-3xl sm:px-6 sm:py-4"><Button variant="outline" onClick={onClose}>取消</Button><Button onClick={onSave}>{isPreOrder ? "保存预增订单" : "保存并排产"}</Button></div></div></div></div>;
}
function MaterialRequirementEditor({ requirements, materials, onAdd, onUpdate, onMaterialChange, onRemove }) {
  const materialMap = Object.fromEntries(materials.map((item) => [item.id, item]));
  return <div className="mt-6 rounded-2xl border bg-slate-50 p-4"><div className="mb-3 flex flex-col gap-2 md:flex-row md:items-center md:justify-between"><div><h3 className="font-semibold">本订单配件需求与预减库存</h3><p className="text-xs text-slate-500">每个配件会按本单到货周期拆成独立采购任务，保存订单后同步预占库存。</p></div><Button size="sm" variant="outline" onClick={onAdd}>新增配件需求</Button></div><div className="space-y-3">{!requirements.length && <Empty text="暂无配件需求，可添加脚套、鼻托、螺丝等具体型号" />}{requirements.map((req, index) => { const material = materialMap[req.materialId]; const available = material ? materialAvailable(material) : 0; const shortage = Math.max(0, Number(req.quantity || 0) - available); const purchaseDays = Math.max(1, Number(req.purchaseDays || material?.purchaseDays || 3)); return <div key={req.id || index} className="grid gap-3 rounded-2xl border bg-white p-3 md:grid-cols-[1.5fr_120px_120px_120px_110px_80px] md:items-end"><MaterialSelect label="配件型号" materials={materials} value={req.materialId} onChange={(value) => onMaterialChange(index, value)} /><MiniInput label={`需求数量/${req.unit || material?.unit || "个"}`} type="number" value={req.quantity} onChange={(value) => onUpdate(index, { quantity: Number(value || 0) })} /><MiniInput label="本单到货周期/天" type="number" value={purchaseDays} onChange={(value) => onUpdate(index, { purchaseDays: Number(value || 1) })} /><div className="text-sm"><span className="text-xs text-slate-500">预计到货</span><p className="font-semibold">{addDays(todayISO(), purchaseDays - 1)}</p></div><div className="text-sm"><span className="text-xs text-slate-500">缺口</span><p className={shortage ? "font-semibold text-red-700" : "font-semibold text-emerald-700"}>{shortage ? `${shortage}${material?.unit || req.unit || "个"}` : "无"}</p><span className="text-xs text-slate-400">可用 {available}{material?.unit || req.unit || "个"}</span></div><Button size="sm" variant="outline" onClick={() => onRemove(index)}>删除</Button></div>; })}</div></div>;
}
function ProcessPlanEditor({ title, processes, onUpdate, onAdd, onInsert, onMove, onRemove, readOnly = false }) {
  const list = clonePlan(processes);
  const [dragIndex, setDragIndex] = useState(null);
  function moveTo(from, to) {
    if (readOnly || from === null || from === to || to < 0 || to >= list.length) return;
    const direction = to > from ? 1 : -1;
    for (let i = from; i !== to; i += direction) onMove?.(i, direction);
  }
  return <div className="mt-6 rounded-2xl border bg-slate-50 p-4"><div className="mb-3 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between"><div><h3 className="font-semibold">{title}</h3><p className="text-xs text-slate-500">可拖动环节调整顺序，也可在环节之间新增。</p></div>{!readOnly && <Button size="sm" variant="outline" onClick={onAdd}>新增环节</Button>}</div><div className="space-y-2">{!list.length && <Empty text="暂无流程，请新增环节" />}{list.map((item, index) => <div key={item.id || index} className="space-y-2">{!readOnly && <div className="flex items-center justify-center"><button type="button" onClick={() => onInsert?.(index)} className="rounded-full border border-dashed border-slate-300 bg-white px-3 py-1 text-xs text-slate-500 hover:border-slate-400 hover:text-slate-700">在此新增环节</button></div>}<div draggable={!readOnly} onDragStart={() => setDragIndex(index)} onDragOver={(event) => event.preventDefault()} onDrop={() => { moveTo(dragIndex, index); setDragIndex(null); }} onDragEnd={() => setDragIndex(null)} className={`grid gap-3 rounded-2xl border bg-white p-3 md:grid-cols-[82px_1.2fr_1fr_120px_140px_150px] md:items-end ${dragIndex === index ? "opacity-50" : ""}`}><div className="flex items-center gap-2 text-sm font-semibold text-slate-400"><span className={!readOnly ? "cursor-grab rounded-lg border bg-slate-50 px-2 py-1 text-slate-500 active:cursor-grabbing" : ""}>#{index + 1}</span></div><MiniInput disabled={readOnly} label="环节名称" placeholder="未命名环节" value={item.name} onChange={(value) => onUpdate(index, "name", value)} /><MiniInput disabled={readOnly} label="负责部门" placeholder="未分配部门" value={item.department} onChange={(value) => onUpdate(index, "department", value)} /><MiniInput disabled={readOnly} label="预计天数" type="number" value={item.days} onChange={(value) => onUpdate(index, "days", value)} /><MiniInput disabled={readOnly} label="提前提醒/小时" type="number" value={item.remindHours} onChange={(value) => onUpdate(index, "remindHours", value)} />{!readOnly && <div className="grid grid-cols-3 gap-1.5"><Button size="sm" variant="outline" disabled={index === 0} onClick={() => onMove?.(index, -1)}>上移</Button><Button size="sm" variant="outline" disabled={index === list.length - 1} onClick={() => onMove?.(index, 1)}>下移</Button><Button size="sm" variant="outline" onClick={() => onRemove(index)}>删除</Button></div>}</div>{!readOnly && index === list.length - 1 && <div className="flex items-center justify-center"><button type="button" onClick={() => onInsert?.(index + 1)} className="rounded-full border border-dashed border-slate-300 bg-white px-3 py-1 text-xs text-slate-500 hover:border-slate-400 hover:text-slate-700">在此新增环节</button></div>}</div>)}</div></div>;
}
function EditableTable({ columns, rows, fields, render, onUpdate, readOnly = false }) {
  const [editing, setEditing] = useState(null);
  const [draftRow, setDraftRow] = useState({});

  function startEdit(row) {
    setEditing(row.id);
    setDraftRow(Object.fromEntries(fields.map((field) => [field, row[field] ?? ""])));
  }
  function saveEdit(row) {
    fields.forEach((field) => {
      if (Object.prototype.hasOwnProperty.call(draftRow, field) && draftRow[field] !== row[field]) {
        onUpdate(row.id, field, draftRow[field]);
      }
    });
    setEditing(null);
    setDraftRow({});
  }

  return <><div className="space-y-3 md:hidden">{rows.map((row) => { const cells = render(row); const isEditing = editing === row.id; return <div key={row.id} className="rounded-2xl border bg-white p-4 shadow-sm"><div className="grid gap-3">{cells.map((cell, index) => { const field = fields[index]; const editable = typeof cell === "string" || typeof cell === "number"; return <div key={`${row.id}-${field}`}><p className="text-xs text-slate-400">{columns[index]}</p>{isEditing && editable ? <input className="mt-1 w-full rounded-lg border px-3 py-2 text-base" value={draftRow[field] === "-" ? "" : draftRow[field] ?? ""} onChange={(event) => setDraftRow((prev) => ({ ...prev, [field]: event.target.value }))} /> : <div className="mt-1 text-sm font-medium text-slate-700">{cell}</div>}</div>; })}</div>{!readOnly && <div className="mt-4"><Button size="sm" variant="outline" className="w-full" onClick={() => isEditing ? saveEdit(row) : startEdit(row)}>{isEditing ? "完成" : "编辑"}</Button></div>}</div>; })}</div><div className="hidden overflow-auto rounded-2xl border bg-white md:block"><table className="w-full min-w-[760px] text-sm"><thead className="bg-slate-100 text-left text-slate-600"><tr>{columns.map((column) => <th key={column} className="p-3">{column}</th>)}{!readOnly && <th className="p-3">操作</th>}</tr></thead><tbody>{rows.map((row) => { const cells = render(row); const isEditing = editing === row.id; return <tr key={row.id} className="border-t">{cells.map((cell, index) => { const field = fields[index]; const editable = typeof cell === "string" || typeof cell === "number"; return <td key={`${row.id}-${field}`} className="p-3">{isEditing && editable ? <input className="w-full rounded-lg border px-2 py-1" value={draftRow[field] === "-" ? "" : draftRow[field] ?? ""} onChange={(event) => setDraftRow((prev) => ({ ...prev, [field]: event.target.value }))} /> : cell}</td>; })}{!readOnly && <td className="p-3"><Button size="sm" variant="outline" onClick={() => isEditing ? saveEdit(row) : startEdit(row)}>{isEditing ? "完成" : "编辑"}</Button></td>}</tr>; })}</tbody></table></div></>;
}
function resizeImage(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = reject;
    reader.onload = () => {
      const image = new Image();
      image.onerror = reject;
      image.onload = () => {
        const maxSize = 1400;
        const scale = Math.min(1, maxSize / Math.max(image.width, image.height));
        const canvas = document.createElement("canvas");
        canvas.width = Math.max(1, Math.round(image.width * scale));
        canvas.height = Math.max(1, Math.round(image.height * scale));
        canvas.getContext("2d").drawImage(image, 0, 0, canvas.width, canvas.height);
        resolve({ id: uid(), name: file.name, dataUrl: canvas.toDataURL("image/jpeg", 0.78) });
      };
      image.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}
function ImageUploader({ images, onChange }) {
  const [busy, setBusy] = useState(false);
  async function addImages(event) {
    const files = Array.from(event.target.files || []).filter((file) => file.type.startsWith("image/"));
    if (!files.length) return;
    setBusy(true);
    try {
      const next = await Promise.all(files.map(resizeImage));
      onChange([...(images || []), ...next].slice(0, 8));
    } finally {
      setBusy(false);
      event.target.value = "";
    }
  }
  return <div className="space-y-3"><label className="block space-y-1 text-sm"><span className="font-medium text-slate-600">图片附件</span><input type="file" accept="image/*" multiple onChange={addImages} className="w-full rounded-xl border bg-white px-3 py-2.5 text-sm file:mr-3 file:rounded-lg file:border-0 file:bg-slate-900 file:px-3 file:py-2 file:text-sm file:text-white" /></label>{busy && <p className="text-sm text-slate-500">正在处理图片...</p>}<div className="grid grid-cols-3 gap-3 sm:grid-cols-4">{(images || []).map((image) => <div key={image.id} className="overflow-hidden rounded-xl border bg-white"><img src={image.dataUrl} alt={image.name || "预增订单图片"} className="h-24 w-full object-cover" /><button type="button" onClick={() => onChange((images || []).filter((item) => item.id !== image.id))} className="w-full border-t px-2 py-1.5 text-xs text-slate-600 hover:bg-slate-50">删除</button></div>)}</div></div>;
}
function FormInput({ label, value, onChange, type = "text" }) {
  return <label className="space-y-1 text-sm"><span className="font-medium text-slate-600">{label}</span><input type={type} value={value} onChange={(event) => onChange(event.target.value)} className="w-full rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm" /></label>;
}
function TextArea({ label, value, onChange, placeholder = "" }) {
  return <label className="space-y-1 text-sm"><span className="font-medium text-slate-600">{label}</span><textarea value={value} placeholder={placeholder} onChange={(event) => onChange(event.target.value)} rows={4} className="w-full resize-y rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm" /></label>;
}
function SelectInput({ label, value, onChange, options, renderOption = (option) => option || "全部" }) {
  return <label className="space-y-1 text-sm"><span className="font-medium text-slate-600">{label}</span><select value={value} onChange={(event) => onChange(event.target.value)} className="w-full rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm">{options.map((option) => <option key={option || "all"} value={option}>{renderOption(option)}</option>)}</select></label>;
}
function MaterialSelect({ label, materials, value, onChange }) {
  return <label className="space-y-1 text-sm"><span className="font-medium text-slate-600">{label}</span><select value={value} onChange={(event) => onChange(event.target.value)} className="w-full rounded-xl border px-3 py-2.5 text-base outline-none focus:ring-2 focus:ring-slate-300 sm:text-sm">{materials.map((item) => <option key={item.id} value={item.id}>{materialLabel(item)} · 可用{materialAvailable(item)}{item.unit} · {item.purchaseDays}天</option>)}</select></label>;
}
function MiniInput({ label, value, onChange, type = "text", disabled = false, placeholder = "" }) {
  return <label className="space-y-1 text-sm"><span className="text-xs text-slate-500">{label}</span><input type={type} min="1" disabled={disabled} placeholder={placeholder} value={value ?? ""} onChange={(event) => onChange(event.target.value)} className="w-full rounded-xl border px-3 py-2.5 text-base placeholder:text-slate-300 disabled:bg-slate-100 disabled:text-slate-500 sm:text-sm" /></label>;
}
