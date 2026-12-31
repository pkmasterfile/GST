import { requireSession } from "./auth.js";
import { applyStoredTheme } from "./utils.js";
import { initAppChrome } from "./chrome.js";

applyStoredTheme();
const session = requireSession(["admin", "staff"]);
initAppChrome(session);

/* To add a tool: create a file in assets/js/tools/ that exports mount(el),
   then add an entry below. */
const TOOLS = [
  {
    id: "excel-gstr1-json",
    name: "Excel → GSTR-1 JSON",
    desc: "Create a GSTR-1 upload file for parties not in this software",
    icon: "fa-file-code",
    load: () => import("./tools/excel-gstr1-json.js"),
  },
  {
    id: "gstr2b-tally",
    name: "GSTR-2B → Tally",
    desc: "Create purchase vouchers in Tally from GSTR-2B",
    icon: "fa-file-import",
    load: () => import("./tools/gstr2b-tally.js"),
  },
  {
    id: "gstr1-json-excel",
    name: "GSTR-1 JSON → Excel",
    desc: "Convert up to 12 months of returns into a single Excel workbook",
    icon: "fa-file-excel",
    load: () => import("./tools/gstr1-json-excel.js"),
  },
];

const boxes = document.getElementById("toolBoxes");
const host = document.getElementById("toolHost");
const mounted = new Map(); // tool id -> container (keeps uploaded files)

for (const t of TOOLS) {
  const a = document.createElement("a");
  a.href = "#" + t.id;
  a.className = "ledger-card is-hoverable tool-box";
  a.innerHTML = `<i class="fa-solid ${t.icon}"></i><strong>${t.name}</strong><span>${t.desc}</span>`;
  boxes.append(a);
}

async function show() {
  const tool = TOOLS.find((t) => "#" + t.id === location.hash);
  boxes.classList.toggle("d-none", !!tool);
  document.getElementById("toolsBack").classList.toggle("d-none", !tool);
  document.getElementById("toolsTitle").textContent = tool ? tool.name : "Tools";
  mounted.forEach((el) => el.classList.add("d-none"));
  if (!tool) return;

  let el = mounted.get(tool.id);
  if (!el) {
    el = document.createElement("div");
    mounted.set(tool.id, el);
    host.append(el);
    try {
      await (await tool.load()).mount(el);
    } catch (err) {
      console.error(err);
      mounted.delete(tool.id);
      el.remove();
      alert("Unable to open the tool. Please check your connection and try again.");
      return;
    }
  }
  el.classList.toggle("d-none", location.hash !== "#" + tool.id);
}

window.addEventListener("hashchange", show);
document.getElementById("toolsBack").addEventListener("click", (e) => {
  e.preventDefault();
  location.hash = "";
});
show();
