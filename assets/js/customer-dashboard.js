import DB from "./db.js";
import { requireSession } from "./auth.js";
import { applyStoredTheme, initials } from "./utils.js";
import { initAppChrome } from "./chrome.js";

applyStoredTheme();
const session = requireSession(["customer"]);

async function init() {
  if (!session || !session.clientId) return;
  initAppChrome(session);
  const client = await DB.get(DB.STORES.clients, session.clientId);
  if (client) renderCompany(client);
}

function renderCompany(client) {
  const set = (id, value) => (document.getElementById(id).textContent = value || "—");
  set("cdBusinessName", client.businessName);
  set("cdInitials", initials(client.businessName || ""));
  set("cdStatus", client.status || "Active");
  set("cdGstin", client.gstin);
  set("cdContact", client.contactPerson);
  set("cdMobile", client.contactPhone);
  set("cdEmail", client.contactEmail);
  set("cdFrequency", client.gstFrequency === "Quarterly" ? "Quarterly (QRMP)" : "Monthly");
  set("cdAddress", client.address);
}

document.addEventListener("DOMContentLoaded", init);
