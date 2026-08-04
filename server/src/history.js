import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";

const dataDir = path.resolve(process.cwd(), "server/.data");
const filePath = path.join(dataDir, "bids.json");
fs.mkdirSync(dataDir, { recursive: true });

function readAll() {
  if (!fs.existsSync(filePath)) return [];
  try { return JSON.parse(fs.readFileSync(filePath, "utf8")); } catch { return []; }
}
function writeAll(items) { fs.writeFileSync(filePath, JSON.stringify(items, null, 2)); }

export function listBids(query = "") {
  const q = String(query).trim().toLowerCase();
  const items = readAll().sort((a,b) => String(b.updatedAt).localeCompare(String(a.updatedAt)));
  if (!q) return items;
  return items.filter((item) => JSON.stringify(item).toLowerCase().includes(q));
}

export function saveBid(bid, status = "Draft") {
  const items = readAll();
  const now = new Date().toISOString();
  const id = bid.id || crypto.randomUUID();
  const existing = items.findIndex((x) => x.id === id);
  const record = { ...bid, id, status, createdAt: existing >= 0 ? items[existing].createdAt : now, updatedAt: now };
  if (existing >= 0) items[existing] = record; else items.push(record);
  writeAll(items);
  return record;
}

export function deleteBid(id) {
  const items = readAll();
  writeAll(items.filter((x) => x.id !== id));
}
