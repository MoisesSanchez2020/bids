import fs from "node:fs";
import path from "node:path";

const dataDir = path.resolve(process.cwd(), "server/.data");
const tokenPath = path.join(dataDir, "microsoft-token.json");
fs.mkdirSync(dataDir, { recursive: true });

let connection = { state: "disconnected", message: "", userCode: "", verificationUri: "", error: "" };
let polling = false;

const tenant = () => process.env.MICROSOFT_TENANT_ID || "organizations";
const clientId = () => {
  if (!process.env.MICROSOFT_CLIENT_ID) throw new Error("MICROSOFT_CLIENT_ID is missing in server/.env");
  return process.env.MICROSOFT_CLIENT_ID;
};
const scope = "offline_access User.Read Mail.Send";
const formBody = (values) => new URLSearchParams(values).toString();
const readToken = () => fs.existsSync(tokenPath) ? JSON.parse(fs.readFileSync(tokenPath, "utf8")) : null;
const writeToken = (token) => fs.writeFileSync(tokenPath, JSON.stringify(token, null, 2), "utf8");

async function fetchProfile(accessToken) {
  const response = await fetch("https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName", {
    headers: { Authorization: `Bearer ${accessToken}` }
  });
  if (!response.ok) return {};
  return response.json();
}

async function pollForToken(device) {
  polling = true;
  let interval = Number(device.interval || 5) * 1000;
  const deadline = Date.now() + Number(device.expires_in || 900) * 1000;
  try {
    while (Date.now() < deadline) {
      await new Promise((resolve) => setTimeout(resolve, interval));
      const response = await fetch(`https://login.microsoftonline.com/${tenant()}/oauth2/v2.0/token`, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: formBody({ grant_type: "urn:ietf:params:oauth:grant-type:device_code", client_id: clientId(), device_code: device.device_code })
      });
      const data = await response.json();
      if (response.ok) {
        const profile = await fetchProfile(data.access_token);
        const stored = {
          ...data,
          expires_at: Date.now() + Number(data.expires_in || 3600) * 1000,
          email: profile.mail || profile.userPrincipalName || "",
          displayName: profile.displayName || ""
        };
        writeToken(stored);
        connection = { state: "connected", email: stored.email, message: "Microsoft account connected." };
        return;
      }
      if (data.error === "authorization_pending") continue;
      if (data.error === "slow_down") { interval += 5000; continue; }
      throw new Error(data.error_description || data.error || "Microsoft sign-in failed.");
    }
    throw new Error("Microsoft sign-in code expired. Start the connection again.");
  } catch (error) {
    connection = { state: "error", error: error.message };
  } finally { polling = false; }
}

export async function getMicrosoftStatus() {
  if (connection.state === "connecting") return connection;
  try {
    clientId();
    const token = readToken();
    if (!token) return { state: "disconnected", email: "" };
    return { state: "connected", email: token.email || "" };
  } catch (error) { return { state: "not_configured", error: error.message }; }
}

export async function startMicrosoftConnection() {
  if (polling) return connection;
  const response = await fetch(`https://login.microsoftonline.com/${tenant()}/oauth2/v2.0/devicecode`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: formBody({ client_id: clientId(), scope })
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error_description || "Unable to start Microsoft sign-in.");
  connection = {
    state: "connecting",
    message: data.message,
    userCode: data.user_code,
    verificationUri: data.verification_uri,
    error: ""
  };
  pollForToken(data);
  return connection;
}

async function refreshAccessToken(token) {
  if (!token?.refresh_token) throw new Error("Microsoft sign-in expired. Connect Outlook again.");
  const response = await fetch(`https://login.microsoftonline.com/${tenant()}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: formBody({ client_id: clientId(), grant_type: "refresh_token", refresh_token: token.refresh_token, scope })
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error_description || "Unable to refresh Microsoft sign-in.");
  const updated = { ...token, ...data, expires_at: Date.now() + Number(data.expires_in || 3600) * 1000 };
  writeToken(updated);
  return updated;
}

async function getAccessToken() {
  let token = readToken();
  if (!token) throw new Error("Connect your Microsoft account before sending email.");
  if (!token.expires_at || Date.now() > token.expires_at - 120000) token = await refreshAccessToken(token);
  return token.access_token;
}

export async function disconnectMicrosoft() {
  if (fs.existsSync(tokenPath)) fs.unlinkSync(tokenPath);
  connection = { state: "disconnected", message: "", userCode: "", verificationUri: "", error: "" };
  return connection;
}

const recipient = (address) => ({ emailAddress: { address } });
export async function sendGraphEmail({ to, cc, subject, body, filename, attachment }) {
  const accessToken = await getAccessToken();
  const parseRecipients = (value) => String(value || "").split(/[;,]/).map((x) => x.trim()).filter(Boolean).map(recipient);
  const response = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
    method: "POST",
    headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      message: {
        subject,
        body: { contentType: "Text", content: body },
        toRecipients: parseRecipients(to),
        ccRecipients: parseRecipients(cc || process.env.DEFAULT_CC),
        attachments: [{
          "@odata.type": "#microsoft.graph.fileAttachment",
          name: filename,
          contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          contentBytes: attachment.toString("base64")
        }]
      },
      saveToSentItems: true
    })
  });
  if (!response.ok) throw new Error(`Microsoft Graph email failed (${response.status}): ${await response.text()}`);
  return { ok: true };
}
