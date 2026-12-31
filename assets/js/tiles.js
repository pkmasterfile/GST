// Dashboard module tiles: tilt on hover and the module search box.
import { toast } from "./utils.js";
const grid = document.getElementById("moduleGrid");
grid.querySelectorAll(".gm-tile").forEach((t) => {
  const f=t.firstChild;
  let x=0,y=0,tx=0,ty=0,run=false;
  // glide towards the mouse a little each frame, so the tilt never jumps
  function glide(){
    x+=(tx-x)*.1;y+=(ty-y)*.1;
    f.style.setProperty('--ry',x+'deg');f.style.setProperty('--rx',y+'deg');
    run=Math.abs(tx-x)+Math.abs(ty-y)>.05;
    if(run)requestAnimationFrame(glide);
  }
  function aim(a,b){tx=a;ty=b;if(!run){run=true;requestAnimationFrame(glide);}}
  t.onpointermove=ev=>{
    if(matchMedia('(prefers-reduced-motion:reduce)').matches)return;
    const r=t.getBoundingClientRect();
    aim(((ev.clientX-r.left)/r.width-.5)*14,(.5-(ev.clientY-r.top)/r.height)*14);
  };
  t.onpointerleave=()=>aim(0,0);
});
document.getElementById("moduleSearch").addEventListener("input", (e) => {
  const v = e.target.value.trim().toLowerCase();
  grid.querySelectorAll(".gm-tile").forEach((t) => { t.hidden = !t.textContent.toLowerCase().includes(v); });
});
grid.querySelector('[href="#"]')?.addEventListener("click", (e) => {
  e.preventDefault();
  toast("Customers page is not available yet.", "info");
});
