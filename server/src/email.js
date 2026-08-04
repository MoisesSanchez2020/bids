import { sendGraphEmail } from "./microsoftGraph.js";

export async function sendBidEmail(payload) {
  return sendGraphEmail(payload);
}
