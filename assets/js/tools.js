import { requireSession } from "./auth.js";
import { applyStoredTheme } from "./utils.js";
import { initAppChrome } from "./chrome.js";

applyStoredTheme();
const session = requireSession(["admin", "staff"]);
initAppChrome(session);

/* Pudhu tool add panna: assets/js/tools/ kulla oru file (mount(el) export pannanum),
   apram keezha oru entry. */
const TOOLS = [
  {
    id: "gstr1-json-excel",
    name: "GSTR-1 JSON → Excel",
    desc: "12 month JSON / ZIP upload panni ore Excel",
    icon: "fa-file-excel",
    load: () => import("./tools/gstr1-json-excel.js"),
  },
];

const boxes = document.getElementById("toolBoxes");
const host = document.getElementById("toolHost");
const mounted = new Map(); // tool id -> container (upload panna files appadiye irukkum)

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
      alert("Tool open aagala. Internet / file check panni marubadiyum try pannunga.");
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
