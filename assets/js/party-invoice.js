// Party login invoicing: the invoice app runs in a frame; this page keeps its data in Firestore.
import DB from "./db.js";
import { requireSession } from "./auth.js";

const session = requireSession(["customer"]);
const note = (t) => (document.getElementById("note").textContent = t);
const DATA = DB.STORES.partyInvoiceData, INV = DB.STORES.partyInvoices;

async function init() {
  const cid = session.clientId;
  const KEY = "a1invoice.party." + cid, DIRTY = KEY + ".dirty";
  const frame = document.getElementById("app");
  const saved = new Map(); // invoice id -> JSON already in the cloud
  let meta = "", queue = Promise.resolve();

  const [client, data, rows] = await Promise.all([
    DB.get(DB.STORES.clients, cid), DB.get(DATA, cid), DB.getByIndex(INV, "clientId", cid),
  ]);
  rows.forEach((r) => saved.set(r.inv.id, JSON.stringify(r.inv)));
  if (data) meta = data.json;

  async function push(allowDelete) {
    const raw = localStorage.getItem(KEY);
    if (!raw) return;
    const { invoices, ...rest } = JSON.parse(raw);
    const json = JSON.stringify(rest);
    note("Saving…");
    if (json !== meta) { await DB.put(DATA, { id: cid, clientId: cid, json }); meta = json; }
    for (const inv of invoices) {
      const s = JSON.stringify(inv);
      if (saved.get(inv.id) === s) continue;
      let amount = 0;
      try { amount = frame.contentWindow.calc(inv).total; } catch { /* app not loaded yet */ }
      await DB.put(INV, { id: `${cid}_${inv.id}`, clientId: cid, no: String(inv.no), date: inv.date,
        buyer: inv.buyer?.name || "", amount, inv });
      saved.set(inv.id, s);
    }
    if (allowDelete) {
      const keep = new Set(invoices.map((i) => i.id));
      for (const id of [...saved.keys()]) {
        if (keep.has(id)) continue;
        const old = await DB.get(INV, `${cid}_${id}`);
        if (old) await DB.put(INV, { ...old, deleted: true, deletedAt: new Date().toISOString() });
        saved.delete(id);
      }
    }
    localStorage.removeItem(DIRTY);
    note("Saved ✓");
  }

  const unsent = localStorage.getItem(DIRTY) && localStorage.getItem(KEY);
  if (!unsent) {
    const state = data
      ? JSON.parse(data.json)
      : { // first visit: company details come from the client record
          company: { name: client?.businessName || "", addr: client?.address || "", gstin: client?.gstin || "",
            code: (client?.gstin || "").slice(0, 2), state: (client?.gstin || "").startsWith("33") ? "Tamil Nadu" : "",
            contact: client?.contactPhone || "", email: client?.contactEmail || "", bank: "", branch: "", acno: "",
            ifsc: "", contact2: "", pan: (client?.gstin || "").slice(2, 12), terms: "", sign: "", logo: "", mobile: "",
            decl: "We declare that this invoice shows the actual price of the goods\ndescribed and that all particulars are true and correct." },
          settings: { nextNo: 1, roundOff: false, logoInit: true }, parties: [], items: [],
        };
    state.invoices = rows.map((r) => r.inv);
    localStorage.setItem(KEY, JSON.stringify(state));
  }

  window.addEventListener("storage", (e) => {
    if (e.key !== KEY) return;
    localStorage.setItem(DIRTY, "1");
    queue = queue.then(() => push(true)).catch(() => note("Not saved online. Check internet."));
  });
  frame.onload = () => {
    note("Ready");
    // changes that did not reach the cloud last time: upload them, without deleting anything
    if (unsent) queue = queue.then(() => push(false)).catch(() => note("Not saved online. Check internet."));
  };
  frame.src = "party-invoice-app.html?party=" + encodeURIComponent(cid);
}
if (session?.clientId) init().catch(() => note("Could not load. Check internet and reopen."));
