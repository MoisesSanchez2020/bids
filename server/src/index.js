import "dotenv/config";
import express from "express";
import cors from "cors";
import multer from "multer";
import path from "node:path";
import fs from "node:fs";
import { fileURLToPath } from "node:url";
import { analyzeBidFile } from "./openai.js";
import { BidSchema } from "./schema.js";
import { BID_WORDING } from "./wording.js";
import { createBudgetWorksheet } from "./document.js";
import { sendBidEmail } from "./email.js";
import { getMicrosoftStatus, startMicrosoftConnection, disconnectMicrosoft } from "./microsoftGraph.js";
import { listBids, saveBid, deleteBid } from "./history.js";

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 20 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => cb(null, file.mimetype.startsWith("image/") || file.mimetype === "application/pdf")
});
app.use(cors());
app.use(express.json({ limit: "4mb" }));

app.get("/api/health", (_req, res) => res.json({ ok: true }));
app.get("/api/wording", (_req, res) => res.json(BID_WORDING));
app.post("/api/analyze", upload.single("file"), async (req, res, next) => {
  try { if (!req.file) return res.status(400).json({ error: "Upload an image or PDF." }); res.json(await analyzeBidFile(req.file)); }
  catch (error) { next(error); }
});
app.post("/api/document", async (req, res, next) => {
  try {
    const bid = BidSchema.parse(req.body);
    const buffer = await createBudgetWorksheet(bid);
    const safe = (bid.projectName || bid.customer || "NorCal_Budget").replace(/[^a-z0-9-_]+/gi, "_");
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", `attachment; filename="${safe}_Budget_Worksheet.docx"`);
    res.send(buffer);
  } catch (error) { next(error); }
});

app.get("/api/microsoft/status", async (_req, res) => res.json(await getMicrosoftStatus()));
app.post("/api/microsoft/connect", async (_req, res, next) => { try { res.json(await startMicrosoftConnection()); } catch (e) { next(e); } });
app.post("/api/microsoft/disconnect", async (_req, res, next) => { try { res.json(await disconnectMicrosoft()); } catch (e) { next(e); } });

app.get("/api/bids", (req, res) => res.json(listBids(req.query.q || "")));
app.post("/api/bids", (req, res, next) => { try { res.json(saveBid(req.body.bid, req.body.status)); } catch (e) { next(e); } });
app.delete("/api/bids/:id", (req, res) => { deleteBid(req.params.id); res.json({ ok: true }); });

app.post("/api/send", async (req, res, next) => {
  try {
    const { bid: rawBid, email } = req.body;
    const bid = BidSchema.parse(rawBid);
    if (!email?.to) return res.status(400).json({ error: "Client email is required." });
    const attachment = await createBudgetWorksheet(bid);
    const filename = `${(bid.projectName || "NorCal").replace(/[^a-z0-9-_]+/gi, "_")}_Budget_Worksheet.docx`;
    await sendBidEmail({ ...email, filename, attachment });
    const saved = saveBid(rawBid, "Sent");
    res.json({ ok: true, bid: saved });
  } catch (error) { next(error); }
});

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const clientDist = path.resolve(__dirname, "../../client/dist");
if (fs.existsSync(clientDist)) {
  app.use(express.static(clientDist));
  app.get("*", (_req, res) => res.sendFile(path.join(clientDist, "index.html")));
}
app.use((error, _req, res, _next) => { console.error(error); res.status(500).json({ error: error.message || "Unexpected server error." }); });
app.listen(process.env.PORT || 4000, () => console.log(`Nor-Cal Bid server running on http://localhost:${process.env.PORT || 4000}`));
