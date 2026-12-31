// Office view: how many invoices each party raised in a month.
import DB from "./db.js";
import { requireSession } from "./auth.js";
import { formatCurrency } from "./utils.js";

const session = requireSession(["admin", "staff"]);
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const dmy = (d) => (d ? d.split("-").reverse().join("-") : "—");

async function init() {
  let [clients, invoices] = await Promise.all([DB.getAll(DB.STORES.clients), DB.getAll(DB.STORES.partyInvoices)]);
  if (session.role === "staff") clients = clients.filter((c) => c.assignedStaffId === session.id);
  const month = document.getElementById("month"), body = document.getElementById("rows");
  month.value = new Date().toLocaleDateString("en-CA").slice(0, 7);
  const draw = () => {
    const list = clients.map((c) => {
      const all = invoices.filter((i) => i.clientId === c.id);
      const inMonth = all.filter((i) => i.date?.startsWith(month.value)).sort((a, b) => a.date.localeCompare(b.date));
      return { c, inMonth, last: all.map((i) => i.date).sort().pop() };
    }).sort((a, b) => b.inMonth.length - a.inMonth.length);
    body.innerHTML = list.map(({ c, inMonth, last }) => `
      <tr role="button" tabindex="0"><td>${esc(c.businessName)}</td><td class="text-end">${inMonth.length}</td>
      <td class="text-end">${formatCurrency(inMonth.reduce((t, i) => t + (i.amount || 0), 0))}</td><td>${dmy(last)}</td></tr>
      <tr hidden><td colspan="4" class="small">${inMonth.map((i) => `${dmy(i.date)} · No. ${esc(i.no)} · ${esc(i.buyer)} · <b>${formatCurrency(i.amount)}</b>`).join("<br>") || "No invoices this month."}</td></tr>`).join("")
      || '<tr><td colspan="4">No clients.</td></tr>';
  };
  body.onclick = body.onkeydown = (e) => {
    if (e.type === "keydown" && e.key !== "Enter") return;
    const next = e.target.closest("tr[role]")?.nextElementSibling;
    if (next) next.hidden = !next.hidden;
  };
  month.onchange = draw;
  draw();
}
if (session) init();
