(() => {
  if (window.__pdfastDockUnified) return;
  window.__pdfastDockUnified = true;

  let raf = 0;

  const syncTop = () => {
    const hdr = document.querySelector("header, nav, .topbar, .toolbar");
    if (!hdr) return;
    const b = Math.round(hdr.getBoundingClientRect().bottom);
    if (b > 0) document.documentElement.style.setProperty("--pdfast-top", b + "px");
  };

  const findBox = (label) => {
    const el = [...document.querySelectorAll("*")].find(
      e => e.children.length === 0 && (e.textContent || "").trim() === label && e.offsetParent !== null
    );
    if (!el) return null;
    let cur = el;
    for (let i = 0; i < 6 && cur; i++, cur = cur.parentElement) {
      const r = cur.getBoundingClientRect();
      if (r.width >= 200 && r.width <= window.innerWidth * 0.6 && r.height >= 100 && !cur.querySelector("canvas")) {
        return cur;
      }
    }
    return el.parentElement;
  };

  const apply = () => {
    raf = 0;
    syncTop();

    const editBox = findBox("Edit PDF");
    const histBox = findBox("Riwayat Edit");
    if (!editBox && !histBox) return;

    // Bersihkan penanda lama
    document.querySelectorAll('[data-pdfast-right-panel], [data-pdfast-right-wrap]').forEach(el => {
      el.removeAttribute("data-pdfast-right-panel");
      el.removeAttribute("data-pdfast-right-wrap");
    });

    // Jika keduanya berada di dalam 1 container yang sama, kunci container itu
    if (editBox && histBox) {
      let common = editBox;
      while (common && !common.contains(histBox)) common = common.parentElement;
      if (common && common !== document.body && !common.querySelector("canvas")) {
        common.setAttribute("data-pdfast-right-panel", "1");
        return;
      }
    }

    // Jika terpisah, satukan ke wrapper fixed tunggal di kanan
    let wrap = document.getElementById("pdfast-right-wrap-el");
    if (!wrap) {
      wrap = document.createElement("div");
      wrap.id = "pdfast-right-wrap-el";
      (document.body || document.documentElement).appendChild(wrap);
    }
    wrap.setAttribute("data-pdfast-right-wrap", "1");
    [editBox, histBox].forEach(box => {
      if (box && box !== wrap && !wrap.contains(box)) wrap.appendChild(box);
    });
  };

  const sched = () => { if (!raf) raf = requestAnimationFrame(apply); };

  const obs = new MutationObserver(muts => {
    for (const m of muts) {
      if (m.type === "childList" && (m.addedNodes.length || m.removedNodes.length)) {
        sched();
        break;
      }
    }
  });

  const boot = () => {
    obs.observe(document.body || document.documentElement, { childList: true, subtree: true });
    window.addEventListener("resize", sched, { passive: true });
    document.addEventListener("click", () => setTimeout(sched, 120), { passive: true });
    apply();
    setTimeout(apply, 300);
  };

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boot, { once: true });
  else boot();
})();