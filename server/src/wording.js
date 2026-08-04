import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const wordingPath = path.resolve(__dirname, "../config/bid-wording.json");
export const BID_WORDING = JSON.parse(fs.readFileSync(wordingPath, "utf8"));

export function resolveWording(codes = []) {
  return [...new Set(codes.map(String))]
    .filter((code) => BID_WORDING[code])
    .map((code) => ({ code, text: BID_WORDING[code] }));
}
