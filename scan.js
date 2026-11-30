/* Pretorius Finance – on-device slip scanner: edge detection, corner adjust, perspective correction, scan enhancement. */
(() => {
  "use strict";
  const MAX_SRC = 2400, MAX_OUT = 2000, DETECT = 480;

  function loadImage(file) {
    return new Promise((res, rej) => {
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => { URL.revokeObjectURL(url); res(img); };
      img.onerror = () => { URL.revokeObjectURL(url); rej(new Error("Couldn't open that photo.")); };
      img.src = url;
    });
  }
  function toCanvas(src, maxSide) {
    const w = src.naturalWidth || src.width, h = src.naturalHeight || src.height;
    const s = Math.min(1, maxSide / Math.max(w, h));
    const c = document.createElement("canvas"); c.width = Math.round(w * s); c.height = Math.round(h * s);
    c.getContext("2d").drawImage(src, 0, 0, c.width, c.height); return c;
  }
  function rotate90(c) {
    const r = document.createElement("canvas"); r.width = c.height; r.height = c.width;
    const g = r.getContext("2d"); g.translate(r.width, 0); g.rotate(Math.PI / 2); g.drawImage(c, 0, 0); return r;
  }

  // ---- find the slip: Otsu threshold, largest bright region, extreme corners
  function detect(src) {
    const c = toCanvas(src, DETECT), w = c.width, h = c.height;
    const d = c.getContext("2d").getImageData(0, 0, w, h).data;
    const g = new Uint8Array(w * h), hist = new Array(256).fill(0);
    for (let i = 0; i < w * h; i++) { const v = (d[i * 4] * 0.299 + d[i * 4 + 1] * 0.587 + d[i * 4 + 2] * 0.114) | 0; g[i] = v; hist[v]++; }
    let sum = 0; for (let t = 0; t < 256; t++) sum += t * hist[t];
    let sB = 0, wB = 0, best = 0, thr = 128;
    for (let t = 0; t < 256; t++) { wB += hist[t]; if (!wB) continue; const wF = w * h - wB; if (!wF) break;
      sB += t * hist[t]; const mB = sB / wB, mF = (sum - sB) / wF, v = wB * wF * (mB - mF) ** 2; if (v > best) { best = v; thr = t; } }
    const lab = new Int32Array(w * h).fill(-1); let bestLab = -1, bestSize = 0, cur = 0;
    const stack = new Int32Array(w * h);
    for (let i = 0; i < w * h; i++) {
      if (g[i] <= thr || lab[i] !== -1) continue;
      let sp = 0, size = 0; stack[sp++] = i; lab[i] = cur;
      while (sp) { const p = stack[--sp]; size++; const x = p % w, y = (p / w) | 0;
        const nb = [x > 0 ? p - 1 : -1, x < w - 1 ? p + 1 : -1, y > 0 ? p - w : -1, y < h - 1 ? p + w : -1];
        for (const q of nb) if (q >= 0 && lab[q] === -1 && g[q] > thr) { lab[q] = cur; stack[sp++] = q; } }
      if (size > bestSize) { bestSize = size; bestLab = cur; } cur++;
    }
    const sx = src.width / w, sy = src.height / h;
    if (bestSize < w * h * 0.08 || bestSize > w * h * 0.985) {
      const m = 0.06; return [[m, m], [1 - m, m], [1 - m, 1 - m], [m, 1 - m]].map(([a, b]) => [a * src.width, b * src.height]);
    }
    let tl = [0, 0, Infinity], tr = [0, 0, -Infinity], br = [0, 0, -Infinity], bl = [0, 0, Infinity];
    for (let i = 0; i < w * h; i++) { if (lab[i] !== bestLab) continue; const x = i % w, y = (i / w) | 0;
      if (x + y < tl[2]) tl = [x, y, x + y]; if (x + y > br[2]) br = [x, y, x + y];
      if (x - y > tr[2]) tr = [x, y, x - y]; if (x - y < bl[2]) bl = [x, y, x - y]; }
    return [tl, tr, br, bl].map(([x, y]) => [x * sx, y * sy]);
  }

  // ---- perspective warp (homography from output rectangle to source quad)
  function solve(A, b) {
    const n = b.length;
    for (let i = 0; i < n; i++) {
      let mx = i; for (let r = i + 1; r < n; r++) if (Math.abs(A[r][i]) > Math.abs(A[mx][i])) mx = r;
      [A[i], A[mx]] = [A[mx], A[i]]; [b[i], b[mx]] = [b[mx], b[i]];
      for (let r = i + 1; r < n; r++) { const f = A[r][i] / A[i][i]; for (let c = i; c < n; c++) A[r][c] -= f * A[i][c]; b[r] -= f * b[i]; }
    }
    const x = new Array(n); for (let i = n - 1; i >= 0; i--) { let s = b[i]; for (let c = i + 1; c < n; c++) s -= A[i][c] * x[c]; x[i] = s / A[i][i]; }
    return x;
  }
  function homography(from, to) {
    const A = [], b = [];
    for (let i = 0; i < 4; i++) { const [x, y] = from[i], [u, v] = to[i];
      A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); b.push(u); A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); b.push(v); }
    const h = solve(A, b); return [...h, 1];
  }
  const dist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);
  function warp(src, q) {
    let W = Math.max(dist(q[0], q[1]), dist(q[3], q[2])), Hh = Math.max(dist(q[0], q[3]), dist(q[1], q[2]));
    const s = Math.min(1, MAX_OUT / Math.max(W, Hh)); W = Math.max(20, Math.round(W * s)); Hh = Math.max(20, Math.round(Hh * s));
    const H = homography([[0, 0], [W, 0], [W, Hh], [0, Hh]], q);
    const sd = src.getContext("2d").getImageData(0, 0, src.width, src.height).data, sw = src.width, sh = src.height;
    const out = document.createElement("canvas"); out.width = W; out.height = Hh;
    const o = out.getContext("2d").createImageData(W, Hh), od = o.data;
    for (let y = 0; y < Hh; y++) for (let x = 0; x < W; x++) {
      const z = H[6] * x + H[7] * y + 1, u = (H[0] * x + H[1] * y + H[2]) / z, v = (H[3] * x + H[4] * y + H[5]) / z;
      const x0 = Math.min(sw - 2, Math.max(0, u | 0)), y0 = Math.min(sh - 2, Math.max(0, v | 0)), fx = Math.min(1, Math.max(0, u - x0)), fy = Math.min(1, Math.max(0, v - y0));
      const i00 = (y0 * sw + x0) * 4, i10 = i00 + 4, i01 = i00 + sw * 4, i11 = i01 + 4, k = (y * W + x) * 4;
      for (let ch = 0; ch < 3; ch++) od[k + ch] = (sd[i00 + ch] * (1 - fx) + sd[i10 + ch] * fx) * (1 - fy) + (sd[i01 + ch] * (1 - fx) + sd[i11 + ch] * fx) * fy;
      od[k + 3] = 255;
    }
    out.getContext("2d").putImageData(o, 0, 0); return out;
  }

  // ---- scan look: divide by local background (integral image), then contrast curve
  function enhance(c) {
    const w = c.width, h = c.height, ctx = c.getContext("2d"), im = ctx.getImageData(0, 0, w, h), d = im.data;
    const g = new Float32Array(w * h); for (let i = 0; i < w * h; i++) g[i] = d[i * 4] * 0.299 + d[i * 4 + 1] * 0.587 + d[i * 4 + 2] * 0.114;
    const I = new Float64Array((w + 1) * (h + 1));
    for (let y = 1; y <= h; y++) { let row = 0; for (let x = 1; x <= w; x++) { row += g[(y - 1) * w + x - 1]; I[y * (w + 1) + x] = I[(y - 1) * (w + 1) + x] + row; } }
    const r = Math.max(8, Math.round(Math.max(w, h) / 24));
    for (let y = 0; y < h; y++) {
      const y0 = Math.max(0, y - r), y1 = Math.min(h, y + r + 1);
      for (let x = 0; x < w; x++) {
        const x0 = Math.max(0, x - r), x1 = Math.min(w, x + r + 1), n = (x1 - x0) * (y1 - y0);
        const mean = (I[y1 * (w + 1) + x1] - I[y0 * (w + 1) + x1] - I[y1 * (w + 1) + x0] + I[y0 * (w + 1) + x0]) / n;
        let v = (g[y * w + x] / Math.max(1, mean)) * 255;
        v = Math.min(1, Math.max(0, (v - 95) / (240 - 95))); v = 255 * Math.pow(v, 1.6);
        const k = (y * w + x) * 4; d[k] = d[k + 1] = d[k + 2] = v;
      }
    }
    const out = document.createElement("canvas"); out.width = w; out.height = h; out.getContext("2d").putImageData(im, 0, 0); return out;
  }

  // ---- editor UI
  function open(file) {
    return new Promise(async (resolve) => {
      let src;
      try { src = toCanvas(await loadImage(file), MAX_SRC); } catch (e) { alert(e.message); resolve(null); return; }
      let quad = detect(src), mode = "scan", result = null;
      const dlg = document.createElement("div"); dlg.className = "scanner";
      dlg.innerHTML = `<div class="scan-top"><button data-a="cancel">Cancel</button><span>Adjust corners</span><button data-a="rotate">Rotate</button></div>
        <div class="scan-stage"><canvas></canvas><svg><polygon/></svg>${[0, 1, 2, 3].map((i) => `<i data-k="${i}"></i>`).join("")}</div>
        <div class="scan-bottom"><button data-a="full">Whole photo</button><button data-a="auto">Auto edges</button><button data-a="crop" class="go">Crop</button></div>
        <div class="scan-result" hidden><div class="scan-top"><button data-a="back">Back</button><span>Your scan</span><span></span></div>
          <div class="scan-out"><canvas></canvas></div>
          <div class="scan-bottom"><button data-a="mode">Colour</button><button data-a="use" class="go">Use scan</button></div></div>`;
      document.body.appendChild(dlg); document.body.classList.add("noscroll");
      const stage = dlg.querySelector(".scan-stage"), cv = stage.querySelector("canvas"), poly = stage.querySelector("polygon"), svg = stage.querySelector("svg");
      const handles = [...stage.querySelectorAll("i")];
      let scale = 1;
      function layout() {
        const maxW = stage.clientWidth, maxH = stage.clientHeight;
        scale = Math.min(maxW / src.width, maxH / src.height);
        cv.width = Math.round(src.width * scale); cv.height = Math.round(src.height * scale);
        cv.getContext("2d").drawImage(src, 0, 0, cv.width, cv.height);
        const ox = (maxW - cv.width) / 2, oy = (maxH - cv.height) / 2;
        cv.style.left = ox + "px"; cv.style.top = oy + "px";
        svg.style.left = ox + "px"; svg.style.top = oy + "px"; svg.setAttribute("width", cv.width); svg.setAttribute("height", cv.height);
        stage._o = [ox, oy]; draw();
      }
      function draw() {
        const [ox, oy] = stage._o;
        poly.setAttribute("points", quad.map(([x, y]) => `${x * scale},${y * scale}`).join(" "));
        handles.forEach((hd, i) => { hd.style.left = ox + quad[i][0] * scale + "px"; hd.style.top = oy + quad[i][1] * scale + "px"; });
      }
      handles.forEach((hd, i) => {
        hd.addEventListener("pointerdown", (e) => {
          e.preventDefault(); hd.setPointerCapture(e.pointerId);
          const move = (ev) => { const rect = cv.getBoundingClientRect();
            quad[i] = [Math.min(src.width, Math.max(0, (ev.clientX - rect.left) / scale)), Math.min(src.height, Math.max(0, (ev.clientY - rect.top) / scale))]; draw(); };
          const up = () => { hd.removeEventListener("pointermove", move); hd.removeEventListener("pointerup", up); };
          hd.addEventListener("pointermove", move); hd.addEventListener("pointerup", up);
        });
      });
      const res = dlg.querySelector(".scan-result"), outCv = res.querySelector("canvas");
      function showResult() {
        const shown = mode === "scan" ? result.scan : result.colour;
        outCv.width = shown.width; outCv.height = shown.height; outCv.getContext("2d").drawImage(shown, 0, 0);
        res.querySelector('[data-a="mode"]').textContent = mode === "scan" ? "Colour" : "Scan look";
        res.hidden = false;
      }
      function close(v) { dlg.remove(); document.body.classList.remove("noscroll"); window.removeEventListener("resize", layout); resolve(v); }
      dlg.addEventListener("click", async (e) => {
        const a = e.target.closest("button") && e.target.closest("button").dataset.a; if (!a) return;
        if (a === "cancel") close(null);
        if (a === "rotate") { src = rotate90(src); quad = detect(src); layout(); }
        if (a === "auto") { quad = detect(src); draw(); }
        if (a === "full") { quad = [[0, 0], [src.width, 0], [src.width, src.height], [0, src.height]]; draw(); }
        if (a === "crop") { e.target.textContent = "Working…"; await new Promise((r) => setTimeout(r, 30));
          const colour = warp(src, quad); result = { colour, scan: enhance(colour) }; e.target.textContent = "Crop"; showResult(); }
        if (a === "back") res.hidden = true;
        if (a === "mode") { mode = mode === "scan" ? "colour" : "scan"; showResult(); }
        if (a === "use") { const c = mode === "scan" ? result.scan : result.colour;
          c.toBlob((b) => close(b), "image/jpeg", 0.85); }
      });
      window.addEventListener("resize", layout);
      requestAnimationFrame(layout);
    });
  }
  window.PFScan = { open, _detect: detect, _warp: warp, _enhance: enhance };
})();
