/*
 * The doc viewer (0.13.1), shared by the Docs page (docs.html) and the team page (teams.html): a full-window view
 * of one doc, with Print and Download, that works on a phone, on a computer and inside the staff artifact.
 *
 * Why not just open the PDF: inside the staff artifact the page is in a sandboxed frame, where a browser won't show a
 * PDF and claude.ai won't open a new tab, and a phone's frame shows only a PDF's first page. So a PDF is drawn page by
 * page with Mozilla's pdf.js (the same files the Import page uses, loaded only when a PDF is opened, from cdnjs with
 * their hashes; tools/build_artifact.js swaps in its own copies for the artifact). A picture is just shown.
 *
 * Print prints only the view (the rest of the page is hidden for print). The door sheets on the team page (0.13.1)
 * use the same view with their own HTML.
 *
 *   WTDocView.file({ title, type, data, fileName })   data: a data: URL (application/pdf or image/*)
 *   WTDocView.sheet({ title, html })                  html: already escaped by the page
 *   WTDocView.close()
 */
(function (root) {
  "use strict";
  const PDFJS = {
    lib: ["https://cdnjs.cloudflare.com/ajax/libs/pdf.js/6.5.438/pdf.min.mjs", "sha384-6MTG6VynDVMfHzijur0VKc9BdrA6HaXHZd+pK6iGWh2acDj3CibR0CRwHizMoy1N"],
    worker: ["https://cdnjs.cloudflare.com/ajax/libs/pdf.js/6.5.438/pdf.worker.min.mjs", "sha384-/+r9qqXFj/8aZJ0d2yiuf6sqAR9T1UyN6NdZoI8cMvzccicdUNx62wDS8JsPedce"]
  };
  const MAX_PAGES = 30;
  let ready = null, url = "", back = null;

  function loadPdfjs() {
    if (root.pdfjsLib && root.pdfjsLib.getDocument) return Promise.resolve(root.pdfjsLib);
    const add = ([src, sri]) => new Promise((ok, no) => {
      const el = document.createElement("script");
      el.type = "module"; el.src = src; el.integrity = sri; el.crossOrigin = "anonymous";
      el.onload = ok; el.onerror = () => no(new Error("The PDF viewer couldn’t load. Check your connection and try again."));
      document.head.appendChild(el);
    });
    ready = ready || add(PDFJS.worker).then(() => add(PDFJS.lib)).then(() => {
      root.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS.worker[0];
      return root.pdfjsLib;
    }).catch(e => { ready = null; throw e; });
    return ready;
  }

  const esc = s => String(s === undefined || s === null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  function bytes(dataUrl) {
    const b = atob(String(dataUrl).split(",")[1] || ""), out = new Uint8Array(b.length);
    for (let i = 0; i < b.length; i++) out[i] = b.charCodeAt(i);
    return out;
  }

  function style() {
    if (document.getElementById("dvStyle")) return;
    const s = document.createElement("style");
    s.id = "dvStyle";
    s.textContent = `
#docview{position:fixed;inset:0;z-index:50;display:flex;flex-direction:column;background:#eceef1}
#docview .dv-bar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:10px 14px calc(10px + env(safe-area-inset-top,0px));background:#fff;border-bottom:1px solid #d9dce1}
#docview .dv-bar h2{flex:1 1 200px;margin:0;font:700 18px/1.3 system-ui,-apple-system,sans-serif;color:#1d2125;overflow-wrap:anywhere}
#docview .dv-bar button,#docview .dv-bar a{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 16px;border:1px solid #c4c8ce;border-radius:8px;background:#fff;color:#1d2125;font:600 15px system-ui,-apple-system,sans-serif;text-decoration:none;cursor:pointer}
#docview .dv-bar .dv-main{background:#1d2125;border-color:#1d2125;color:#fff}
#docview .dv-body{flex:1;overflow:auto;-webkit-overflow-scrolling:touch;padding:14px}
#docview .dv-body canvas,#docview .dv-body img{display:block;max-width:100%;height:auto;margin:0 auto 14px;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.15)}
#docview .dv-msg{margin:40px auto;max-width:420px;text-align:center;font:16px/1.4 system-ui,-apple-system,sans-serif;color:#4a5058}
#docview .dv-sheet{max-width:800px;margin:0 auto;background:#fff;padding:28px 32px;box-shadow:0 1px 3px rgba(0,0,0,.15);font:15px/1.35 system-ui,-apple-system,sans-serif;color:#111}
@media print{
  @page{margin:12mm}
  body>*:not(#docview){display:none!important}
  #docview{position:static;display:block;background:#fff}
  #docview .dv-bar,#docview .dv-msg{display:none}
  #docview .dv-body{overflow:visible;padding:0}
  #docview .dv-body canvas,#docview .dv-body img{box-shadow:none;margin:0 auto;page-break-after:always;max-height:100vh;width:auto}
  #docview .dv-sheet{box-shadow:none;padding:0;max-width:none}
}`;
    document.head.appendChild(s);
  }

  /** The view, with its bar: title, Print, Download (files) and Close. Focus goes back where it was on Close. */
  function frame(title, download) {
    close();
    style();
    back = document.activeElement;
    const v = document.createElement("div");
    v.id = "docview";
    v.setAttribute("role", "dialog");
    v.setAttribute("aria-modal", "true");
    v.setAttribute("aria-label", title);
    v.innerHTML = `<div class="dv-bar"><h2>${esc(title)}</h2><button class="dv-main" data-dv="print">Print</button>${download ? `<a data-dv="download" href="${esc(download.href)}" download="${esc(download.name)}">Download</a>` : ""}<button data-dv="close">Close</button></div><div class="dv-body" tabindex="-1"></div>`;
    document.body.appendChild(v);
    // The page behind stays still while the view is open (on a phone it would scroll under it).
    document.documentElement.style.overflow = "hidden";
    v.addEventListener("click", e => {
      const b = e.target.closest("[data-dv]");
      if (!b) return;
      if (b.dataset.dv === "print") { e.preventDefault(); root.print(); }
      if (b.dataset.dv === "close") { e.preventDefault(); close(); }
    });
    v.addEventListener("keydown", e => { if (e.key === "Escape") close(); });
    v.querySelector('[data-dv="close"]').focus();
    return v.querySelector(".dv-body");
  }

  async function file(d) {
    const type = String(d.type || ""), raw = bytes(d.data);
    url = URL.createObjectURL(new Blob([raw], { type }));
    const body = frame(d.title, { href: url, name: d.fileName || d.title });
    if (/^image\//.test(type)) { body.innerHTML = `<img src="${esc(d.data)}" alt="${esc(d.title)}">`; return; }
    body.innerHTML = `<p class="dv-msg">Opening…</p>`;
    try {
      const lib = await loadPdfjs(), pdf = await lib.getDocument({ data: raw }).promise;
      if (!document.getElementById("docview")) return;
      body.innerHTML = "";
      const n = Math.min(pdf.numPages, MAX_PAGES), width = Math.max(320, Math.min(body.clientWidth - 28, 900));
      for (let i = 1; i <= n; i++) {
        const pg = await pdf.getPage(i), one = pg.getViewport({ scale: 1 });
        // Drawn at twice the size it shows, so it prints sharp.
        const vp = pg.getViewport({ scale: (width / one.width) * 2 }), c = document.createElement("canvas");
        c.width = Math.floor(vp.width); c.height = Math.floor(vp.height);
        c.style.width = Math.floor(vp.width / 2) + "px";
        c.setAttribute("aria-label", d.title + ", page " + i + " of " + pdf.numPages);
        body.appendChild(c);
        await pg.render({ canvasContext: c.getContext("2d"), viewport: vp }).promise;
      }
      if (pdf.numPages > n) body.insertAdjacentHTML("beforeend", `<p class="dv-msg">This shows the first ${n} pages. Download it for the rest.</p>`);
    } catch (e) {
      body.innerHTML = `<p class="dv-msg">${esc(e && e.message && /viewer/.test(e.message) ? e.message : "This PDF couldn’t be shown here. Download it instead.")}</p>`;
    }
  }

  function sheet(d) {
    const body = frame(d.title, null);
    body.innerHTML = `<div class="dv-sheet">${d.html}</div>`;
  }

  function close() {
    const v = document.getElementById("docview");
    if (v) v.remove();
    document.documentElement.style.overflow = "";
    if (url) { URL.revokeObjectURL(url); url = ""; }
    if (back && back.focus && document.contains(back)) back.focus();
    back = null;
  }

  root.WTDocView = { file, sheet, close, isOpen: () => !!document.getElementById("docview") };
})(typeof window !== "undefined" ? window : globalThis);
