import OpenAI from "openai";
import { BidSchema } from "./schema.js";
import { BID_WORDING } from "./wording.js";

function extractJson(text) {
  const cleaned = text.trim().replace(/^```json\s*/i, "").replace(/```$/i, "").trim();
  const first = cleaned.indexOf("{");
  const last = cleaned.lastIndexOf("}");
  if (first < 0 || last < first) throw new Error("AI did not return valid JSON.");
  return JSON.parse(cleaned.slice(first, last + 1));
}

export async function analyzeBidFile(file) {
  if (!process.env.OPENAI_API_KEY) throw new Error("OPENAI_API_KEY is missing in server/.env");
  const client = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });
  const model = process.env.OPENAI_MODEL || "gpt-4.1-mini";
  const instructions = `Read this Nor-Cal Scaffolding handwritten or printed bid sheet. Return ONLY JSON with these keys:
{
  "bidNumber":"", "date":"", "estimator":"", "customer":"", "contact":"", "phone":"", "email":"",
  "projectName":"", "projectAddress":"", "scope":"", "baseBid":null, "rentalPeriodDays":30,
  "monthlyRental":null, "pda":null, "alternates":[{"description":"","amount":null}],
  "wordingCodes":[], "notes":""
}
Rules:
- Do not invent missing information.
- Money values must be numbers without dollar signs or commas.
- wordingCodes must contain only codes visibly written or checked on the bid.
- Valid wording codes are: ${Object.keys(BID_WORDING).join(", ")}.
- Preserve names, addresses, email, phone, scope and handwritten notes as accurately as possible.
- PDA means per-day amount after the included rental period.`;

  let content;
  if (file.mimetype === "application/pdf") {
    content = [
      { type: "input_text", text: instructions },
      { type: "input_file", filename: file.originalname || "bid.pdf", file_data: `data:application/pdf;base64,${file.buffer.toString("base64")}` }
    ];
  } else {
    content = [
      { type: "input_text", text: instructions },
      { type: "input_image", image_url: `data:${file.mimetype};base64,${file.buffer.toString("base64")}`, detail: "high" }
    ];
  }

  const response = await client.responses.create({ model, input: [{ role: "user", content }] });
  return BidSchema.parse(extractJson(response.output_text));
}
