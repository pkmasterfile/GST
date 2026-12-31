/**
 * GST MASTER — Shared App Chrome
 * Wires the sidebar / topbar behaviour common to every authenticated
 * page: user info, role-based nav visibility, theme toggle, mobile
 * sidebar drawer, logout. Import once per page after requireSession().
 */

import { logout } from "./auth.js";
import { toggleTheme, initials } from "./utils.js";
import DB from "./db.js";

export function initAppChrome(session) {
  if (!session) return;

  // Best-effort, non-blocking: permanently clear anything that's been
  // sitting in Trash past its 30-day hold. Cheap no-op most loads.
  DB.purgeExpiredTrash().catch(() => {});

  const nameEl = document.getElementById("sidebarUserName");
  const roleEl = document.getElementById("sidebarUserRole");
  const avatarEl = document.getElementById("sidebarUserAvatar");
  const welcomeEl = document.getElementById("topbarWelcome");

  if (nameEl) nameEl.textContent = session.name;
  if (roleEl) roleEl.textContent = session.role.charAt(0).toUpperCase() + session.role.slice(1);
  if (avatarEl) avatarEl.textContent = initials(session.name) || "GM";
  if (welcomeEl) welcomeEl.textContent = `Welcome, ${session.name.split(" ")[0]}`;

  if (session.role !== "admin") {
    document.querySelectorAll("[data-admin-only]").forEach((el) => el.remove());
  }
  if (session.role === "customer") {
    document.querySelectorAll("[data-staff-plus]").forEach((el) => el.remove());
  }
  if (session.role !== "staff") {
    document.querySelectorAll("[data-staff-only]").forEach((el) => el.remove());
  }

  document.getElementById("logoutBtn")?.addEventListener("click", (e) => {
    e.preventDefault();
    logout();
  });

  document.getElementById("themeToggleBtn")?.addEventListener("click", () => {
    const next = toggleTheme();
    const icon = document.querySelector("#themeToggleBtn i");
    if (icon) icon.className = next === "dark" ? "fa-solid fa-sun" : "fa-solid fa-moon";
  });

  if (session.role !== "customer") buildSideBar(session);
}

// Icon side bar shown on every signed-in page: [name, page, who, starts a new group, icon]
const NAV = [
  ["Dashboard", "dashboard.html", "staff", 0, "M3 11l9-8 9 8M5 10v11h5v-6h4v6h5V10"],
  ["Clients", "clients.html", "staff", 1, "M9 11a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7ZM2 20c0-4 3-6 7-6s7 2 7 6M16 4a3.5 3.5 0 0 1 0 7M18 14c2.5.6 4 2.6 4 6"],
  ["GST Filing", "gst-filing.html", "staff", 0, "M6 3h8l5 5v13H6ZM14 3v5h5M9 13h7M9 17h7"],
  ["GSTR1 Excel", "gstr1-json.html", "staff", 0, "M6 3h8l5 5v13H6ZM14 3v5h5M9 12l6 6M15 12l-6 6"],
  ["Tools", "tools.html", "staff", 0, "M14 6a4 4 0 0 0 5 5l-9 9-4-4 9-9ZM4 4l6 6"],
  ["Payments", "payments.html", "staff", 0, "M7 5h11M7 9h11M7 5c8 0 8 9 0 9l8 7"],
  ["Invoice Master", "invoice-master.html", "staff", 0, "M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2ZM9 8h6M9 12h6"],
  ["Staff", "staff.html", "admin", 1, "M12 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8ZM4 21c0-5 4-7 8-7s8 2 8 7M12 14v5"],
  ["Reports", "reports.html", "admin", 1, "M4 4v16h17M8 16v-5M13 16V8M18 16v-8"],
  ["Settings", "settings.html", "admin", 0, "M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6ZM12 2v3M12 19v3M2 12h3M19 12h3M5 5l2 2M17 17l2 2M19 5l-2 2M7 17l-2 2"],
  ["Backup", "backup.html", "admin", 0, "M3 4h18v5H3ZM5 9v11h14V9M10 13h4"],
];

function buildSideBar(session) {
  const header = document.querySelector(".gm-header");
  if (!header || document.getElementById("gmRail")) return;

  const allowed = session.role === "customer"
    ? [["My Dashboard", "customer-dashboard.html", "", 0, NAV[0][4]]]
    : NAV.filter((n) => session.role === "admin" || n[2] === "staff");
  const here = window.location.pathname.split("/").pop() || "dashboard.html";

  const rail = document.createElement("nav");
  rail.id = "gmRail";
  rail.className = "gm-rail";
  rail.setAttribute("aria-label", "Main menu");
  rail.innerHTML = allowed.map(([name, page, , group, icon]) =>
    `<a href="${page}" data-name="${name}" aria-label="${name}" class="${group ? "gm-group " : ""}${page === here ? "active" : ""}">` +
    `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${icon}"/></svg><span>${name}</span></a>`
  ).join("");

  const burger = document.createElement("button");
  burger.type = "button";
  burger.className = "gm-burger";
  burger.setAttribute("aria-label", "Show or hide menu names");
  burger.innerHTML = '<i class="fa-solid fa-bars"></i>';

  const shade = document.createElement("div");
  shade.className = "gm-shade";

  header.prepend(burger);
  header.after(rail, shade);
  document.body.classList.add("gm-has-rail");

  // Wide screens remember whether names are shown; phones always start closed.
  const wide = () => window.matchMedia("(min-width: 769px)").matches;
  const setOpen = (open) => {
    document.body.classList.toggle("gm-rail-open", open);
    burger.setAttribute("aria-expanded", String(open));
  };
  setOpen(wide() && localStorage.getItem("gstm_rail") === "open");
  burger.addEventListener("click", () => {
    const open = !document.body.classList.contains("gm-rail-open");
    setOpen(open);
    if (wide()) localStorage.setItem("gstm_rail", open ? "open" : "closed");
  });
  shade.addEventListener("click", () => setOpen(false));
}
