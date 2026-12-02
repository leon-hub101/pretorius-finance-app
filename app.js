/* Pretorius Finance – phone app. Reads _App/app_data.json from OneDrive, uploads slips and hours entries. */
(() => {
  "use strict";
  const C = window.PF_CONFIG;
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const LS = { folder: "pf.folder", data: "pf.data", tab: "pf.tab", month: "pf.month" };
  const $ = (s, el = document) => el.querySelector(s);
  const view = $("#view");
  let pca, account, data = null, state = { tab: localStorage.getItem(LS.tab) || "home", month: null, ent: null, ytd: false };
  const me = () => ((account && account.username) || "").toLowerCase().includes("marzelle") ? "Marzelle" : "Leon";

  // ---------------------------------------------------------------- helpers
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const fmt = new Intl.NumberFormat("en-ZA", { style: "currency", currency: "ZAR", maximumFractionDigits: 0 });
  const R = (n) => fmt.format(Math.round(n || 0));
  const sign = (n) => (n < -0.5 ? "neg" : n > 0.5 ? "pos" : "");
  const sum = (a, b) => a + b;
  // short, uniform account label: bank abbreviation, last 4 digits, owner – "Disc 7820 · Marzelle", "Cap 5425 · S3RVE"
  const BANKS = [[/capitec/i, "Cap"], [/discovery/i, "Disc"], [/nedbank/i, "Ned"], [/airbnb/i, "Airbnb"], [/cash/i, "Cash"]];
  function acctOwner(name) { const b = data && (data.balances || []).find((x) => x.account === name); return b ? (b.person || b.owner || "") : ""; }
  function acctLabel(name) {
    const b = data && (data.balances || []).find((x) => x.account === name);
    if (!b) return String(name || "");
    const bank = (BANKS.find(([re]) => re.test(b.account)) || [null, b.account])[1];
    const l4 = ((String(b.number || "").match(/\d{4,}/) || [""])[0]).slice(-4);
    const who = b.person || b.owner || "";
    return [bank, l4].filter(Boolean).join(" ") + (who ? ` · ${who}` : "");
  }
  function toast(msg, ms = 2600) { const t = $("#toast"); t.textContent = msg; t.hidden = false; clearTimeout(t._h); t._h = setTimeout(() => (t.hidden = true), ms); }
  function encPath(p) { return p.split("/").map(encodeURIComponent).join("/"); }

  // ---------------------------------------------------------------- auth
  async function initAuth() {
    pca = new msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: C.authority, redirectUri: location.origin + "/" },
      cache: { cacheLocation: "localStorage" },
    });
    await pca.initialize();
    const res = await pca.handleRedirectPromise().catch((e) => { $("#signinMsg").textContent = e.message; return null; });
    account = (res && res.account) || pca.getAllAccounts()[0] || null;
    if (account) pca.setActiveAccount(account);
  }
  async function token() {
    try {
      const r = await pca.acquireTokenSilent({ scopes: C.scopes, account });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError || e.errorCode === "no_tokens_found") {
        await pca.acquireTokenRedirect({ scopes: C.scopes, account });
      }
      throw e;
    }
  }
  async function graph(path, opts = {}) {
    const t = await token();
    let res;
    try {
      res = await fetch(path.startsWith("http") ? path : GRAPH + path, {
        ...opts, headers: { Authorization: "Bearer " + t, ...(opts.headers || {}) },
      });
    } catch (e) { throw new Error(`network error calling Microsoft Graph (${e.message})`); }
    if (!res.ok) { const err = new Error(`${res.status} ${res.statusText}`); err.status = res.status; throw err; }
    return res;
  }

  // ---------------------------------------------------------------- folder
  async function locateFolder(force = false) {
    if (!force) { const f = JSON.parse(localStorage.getItem(LS.folder) || "null"); if (f) return f; }
    let f = null;
    try {
      const it = await (await graph(`/me/drive/root:/${encPath(C.ownerPath)}`)).json();
      f = { driveId: it.parentReference.driveId, itemId: it.id, how: "own OneDrive" };
    } catch (e) { if (![403, 404, 400].includes(e.status)) throw e; }   // not in this person's own OneDrive (or no OneDrive yet)
    if (!f) {
      try {
        const sw = await (await graph(`/me/drive/sharedWithMe?allowexternal=true`)).json();
        const hit = (sw.value || []).find((x) => (x.name || "") === C.sharedName && x.remoteItem);
        if (hit) f = { driveId: hit.remoteItem.parentReference.driveId, itemId: hit.remoteItem.id, how: "shared with you" };
      } catch (e) { /* fall through */ }
    }
    if (!f) {
      const link = prompt("Paste the OneDrive sharing link for the Pretorius_Finance folder (Leon can create it with Share → Copy link):");
      if (!link) throw new Error("No folder link given.");
      const b64 = btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
      let it;
      try {
        // redeemSharingLink grants this signed-in person lasting access through the link (needed for "specific people" links)
        it = await (await graph(`/shares/u!${b64}/driveItem`, { headers: { Prefer: "redeemSharingLink" } })).json();
      } catch (e) {
        throw new Error(e.status === 403
          ? "403 – this Microsoft account isn't allowed to open that link. Share the folder with this exact account (Can edit) and sign in with it."
          : "opening the sharing link: " + e.message);
      }
      const rid = it.remoteItem || it;
      f = { driveId: (rid.parentReference || it.parentReference).driveId, itemId: rid.id, how: "sharing link" };
    }
    localStorage.setItem(LS.folder, JSON.stringify(f));
    return f;
  }
  const itemPath = (f, rel) => `/drives/${f.driveId}/items/${f.itemId}:/${encPath(rel)}`;

  // ---------------------------------------------------------------- data
  async function loadData(showToast) {
    let f;
    try { f = await locateFolder(); } catch (e) { throw new Error("Finding the Pretorius_Finance folder: " + e.message); }
    let meta;
    try { meta = await (await graph(itemPath(f, C.dataFile) + "?select=id,size,lastModifiedDateTime,@microsoft.graph.downloadUrl")).json(); }
    catch (e) { if (e.status === 404) localStorage.removeItem(LS.folder); throw new Error("Reading app_data.json details: " + e.message); }
    const url = meta["@microsoft.graph.downloadUrl"];
    if (!url) throw new Error("OneDrive gave no download link for app_data.json.");
    let res;
    try { res = await fetch(url, { cache: "no-store" }); } catch (e) { throw new Error("Downloading app_data.json: " + e.message); }
    if (!res.ok) throw new Error(`Downloading app_data.json: ${res.status}`);
    data = await res.json();
    localStorage.setItem(LS.data, JSON.stringify(data));
    if (showToast) toast("Data refreshed");
    afterData();
  }
  function afterData() {
    const sel = $("#month"); sel.hidden = false; $("#menuBtn").hidden = false; $("#tabs").hidden = false;
    const active = data.months.map((m, i) => ({ ...m, i })).filter((m) => m.active);
    const today = new Date(); const key = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}`;
    const saved = sessionStorage.getItem(LS.month);
    // open on this month once it has bank lines; until then (e.g. 1st of the month) open on the latest month that has them
    const hasTx = (i) => (data.lines || []).some((l) => Math.abs((l.actual || [])[i] || 0) > 0.005);
    const withTx = active.filter((m) => hasTx(m.i));
    const cur = active.find((m) => m.key === key);
    let pick = active.find((m) => m.key === saved) || (cur && hasTx(cur.i) ? cur : withTx[withTx.length - 1]) || cur || active[active.length - 1];
    sel.innerHTML = active.map((m) => `<option value="${m.i}">${esc(m.label)}</option>`).join("");
    state.month = pick ? pick.i : 0; sel.value = state.month;
    $("#stamp").textContent = `Data written by the daily run: ${new Date(data.generated).toLocaleString("en-ZA")}`;
    render();
  }
  const firstActive = () => data.months.findIndex((m) => m.active);
  const pickVal = (arr) => state.ytd ? arr.slice(Math.max(0, firstActive()), state.month + 1).reduce(sum, 0) : arr[state.month] || 0;

  // ---------------------------------------------------------------- views
  function render() {
    document.querySelectorAll(".tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === state.tab));
    ({ home, budgets, add, accounts, review }[state.tab] || home)();
    window.scrollTo(0, 0);
  }
  function staleNote() {
    const age = (Date.now() - new Date(data.generated).getTime()) / 36e5;
    return age > 36 ? `<div class="stale">These figures are from ${new Date(data.generated).toLocaleDateString("en-ZA")} – the daily run hasn't updated them since. Is the PC on?</div>` : "";
  }

  function home() {
    const m = state.month, b = data.cash.budget, a = data.cash.actual;
    const s3 = (x) => x.s3Income[m] - x.s3Costs[m] - (x.mansioCosts[m] - x.mansioIncome[m]);
    const card = (title, sub, rows) => `<div class="card"><div class="head"><span class="title">${title}</span><span class="sub">${sub}</span></div>
      <div class="cols"><span class="hdr"></span><span class="hdr r">Budget</span><span class="hdr r">Actual</span>
      ${rows.map(([k, bv, av, tot]) => `<span class="${tot ? "k total" : "k"}" style="${tot ? "font-weight:600" : "color:var(--soft)"}">${k}</span>
        <span class="r num ${tot ? sign(bv) : ""}">${R(bv)}</span><span class="r num ${tot ? sign(av) : ""}">${R(av)}</span>`).join("")}</div></div>`;
    view.innerHTML = staleNote() + `<p class="eyebrow">${esc(data.months[m].label)}</p><h2>How the money moved</h2>` +
      card("S3RVE", "Capitec · card 5655", [
        ["Income", b.s3Income[m], a.s3Income[m]], ["S3RVE lines", -b.s3Costs[m], -a.s3Costs[m]],
        ["Mansio's net", b.mansioIncome[m] - b.mansioCosts[m], a.mansioIncome[m] - a.mansioCosts[m]],
        ["Left in S3RVE", s3(b), s3(a), true]]) +
      card("Leon", "Discovery 3308", [["Take-home", b.leonIn[m], a.leonIn[m]], ["Spent", -b.leonOut[m], -a.leonOut[m]],
        ["Left", b.leonIn[m] - b.leonOut[m], a.leonIn[m] - a.leonOut[m], true]]) +
      card("Marzelle", "Discovery", [["Take-home", b.marzIn[m], a.marzIn[m]], ["Spent", -b.marzOut[m], -a.marzOut[m]],
        ["Left", b.marzIn[m] - b.marzOut[m], a.marzIn[m] - a.marzOut[m], true]]) +
      card("Mansio", "Capitec", [["Income", b.mansioIncome[m], a.mansioIncome[m]], ["Mansio lines", -b.mansioCosts[m], -a.mansioCosts[m]],
        ["Net", b.mansioIncome[m] - b.mansioCosts[m], a.mansioIncome[m] - a.mansioCosts[m], true]]) +
      `<p class="fine">${(data.obligations || []).length ? `${data.obligations.length} letter(s) to confirm · ` : ""}${data.counts.review} to review · ${data.counts.pending} slips waiting for a bank line · ${data.counts.transactions} transactions in the ledger.</p>`;
  }

  function budgets() {
    const tab = state.ent || me();
    const person = tab === "Leon" || tab === "Marzelle" ? tab : null;
    const other = person === "Leon" ? "Marzelle" : "Leon";
    const ent = person ? "Household" : tab;
    const lines = data.lines.filter((l) => l.entity === ent && (l.type === "Income" || l.type === "Expense"));
    let groups;
    if (person) groups = [["Take-home", (l) => l.type === "Income" && l.line.includes(person)],
      [`${person}'s lines`, (l) => l.type === "Expense" && l.paidBy === person],
      [`Not on the budget – paid by ${person}`, (l) => l.type === "Expense" && !l.paidBy && (l.payer || "") === person]];
    else if (ent === "S3RVE") groups = [["Income", (l) => l.type === "Income"], ["S3RVE lines", (l) => l.type === "Expense" && l.paidBy], ["Not on the budget", (l) => l.type === "Expense" && !l.paidBy]];
    else { const props = [...new Set(lines.map((l) => l.property || "Mansio General"))];
      groups = [["Income", (l) => l.type === "Income"], ...props.map((p) => [p, (l) => l.type === "Expense" && (l.property || "Mansio General") === p])]; }
    const row = (l) => {
      const bv = pickVal(l.budget), av = pickVal(l.actual), inc = l.type === "Income";
      const op = person && l.paidBy === person ? pickVal(l.otherPaid || []) : 0;
      if (!bv && !av) return "";
      const left = bv - av, pct = bv ? Math.min(100, (av / bv) * 100) : 100;
      const over = !inc && av > bv + 0.5;
      return `<div class="line"><div class="top-row"><span class="name ${l.paidBy === "Marzelle" ? "purple" : ""}">${esc(l.line)}</span>
        <span class="num">${R(av)} <span class="fine">/ ${R(bv)}</span></span></div>
        <div class="meter ${over ? "over" : inc ? "inc" : ""}"><i style="width:${pct.toFixed(1)}%"></i></div>
        <div class="meta"><span>${inc ? (av >= bv ? "Received" : "Still to come") : over ? "Over budget" : state.ytd ? "Envelope left" : "Left this month"}${op ? ` · incl. ${R(op)} paid by ${other}` : ""}</span>
        <span class="num ${inc ? "" : sign(left)}">${R(inc ? av - bv : left)}</span></div></div>`;
    };
    let html = `<div class="seg">${["Leon", "Marzelle", "S3RVE", "Mansio"].map((e) => `<button data-ent="${e}" class="${e === tab ? "on" : ""}">${e}</button>`).join("")}</div>
      <div class="toggle"><label><input type="radio" name="per" value="m" ${state.ytd ? "" : "checked"}> ${esc(data.months[state.month].label)}</label>
      <label><input type="radio" name="per" value="y" ${state.ytd ? "checked" : ""}> Year to date</label></div>`;
    if (person) {
      const a = data.cash.actual, key = person === "Leon" ? "leon" : "marz";
      const tin = pickVal(a[key + "In"]), tout = pickVal(a[key + "Out"]);
      const onOther = pickVal((person === "Leon" ? a.leonOnMarz : a.marzOnLeon) || []);
      const notB = lines.filter((l) => !l.paidBy && (l.payer || "") === person && l.type === "Expense").map((l) => pickVal(l.actual)).reduce(sum, 0);
      html += `<div class="card"><div class="head"><span class="title">What ${person} paid</span><span class="sub">${state.ytd ? "year to date" : "this month"}</span></div>
        <div class="kv"><span class="k">Take-home</span><span class="num">${R(tin)}</span></div>
        <div class="kv"><span class="k">On own lines</span><span class="num">${R(tout - onOther - notB)}</span></div>
        <div class="kv"><span class="k">On ${other}'s lines</span><span class="num">${R(onOther)}</span></div>
        <div class="kv"><span class="k">Not on the budget</span><span class="num">${R(notB)}</span></div>
        <div class="kv total"><span>Left</span><span class="num ${sign(tin - tout)}">${R(tin - tout)}</span></div></div>`;
    }
    for (const [title, fn] of groups) {
      const ls = lines.filter(fn); const body = ls.map(row).join("");
      if (!body) continue;
      const tb = ls.map((l) => pickVal(l.budget)).reduce(sum, 0), ta = ls.map((l) => pickVal(l.actual)).reduce(sum, 0);
      html += `<h3>${esc(title)} · <span class="num">${R(ta)} / ${R(tb)}</span></h3>${body}`;
    }
    view.innerHTML = html;
    view.querySelectorAll(".seg button").forEach((b) => (b.onclick = () => { state.ent = b.dataset.ent; budgets(); }));
    view.querySelectorAll("input[name=per]").forEach((r) => (r.onchange = () => { state.ytd = r.value === "y"; budgets(); }));
  }

  function accounts() {
    const by = (o) => data.balances.filter((b) => b.owner === o);
    const block = (o) => { const bs = by(o); if (!bs.length) return "";
      return `<h3>${o}</h3>` + bs.map((b) => `<div class="kv"><span class="k">${esc(acctLabel(b.account))}</span><span class="num">${R(b.balance)}</span></div>`).join(""); };
    view.innerHTML = staleNote() + `<h2>Accounts</h2><p class="fine">Opening balance on Settings plus every imported bank line.</p>
      <div class="card">${block("S3RVE")}${block("Mansio")}${block("Household")}</div>
      <h2>Loans between you</h2><div class="card">${data.loans.map((l) => `<div class="kv"><span class="k">${esc(l.meaning)}</span><span class="num">${l.amount ? R(l.amount) : "–"}</span></div>`).join("")}</div>
      <h2>Axnosis hours</h2><div class="card"><div class="cols"><span class="hdr">Month</span><span class="hdr r">Hours</span><span class="hdr r">Invoice</span>
      ${data.hours.map((h, i) => data.months[i].active ? `<span>${esc(data.months[i].label)}</span><span class="r num">${h.hours ?? `<span class="fine">${h.planned} plan</span>`}</span><span class="r num">${R(h.invoice)}</span>` : "").join("")}</div></div>`;
  }

  // ---------------------------------------------------------------- review: answer from the phone
  const ANS = "pf.answered";
  const answered = () => { try { return JSON.parse(localStorage.getItem(ANS) || "{}"); } catch (e) { return {}; } };
  function suggestKeyword(desc) {
    let d = String(desc || "").replace(/^(Apple Pay|POS Purchase|Card on file|Online|External Payment:|Immediate Payment:|Payment Received:)\s*/i, "")
      .replace(/^(Yoco|S2S|HPY|PP|EPC|AP|DL|PAYFAST)\s*\*\s*/i, "").replace(/\|.*$/, "");
    const words = d.split(/\s+/).filter((w) => /[A-Za-z]{2,}/.test(w));
    return (words[0] || "").length >= 5 ? words[0] : words.slice(0, 2).join(" ");
  }
  function review() {
    const done = answered(), open = new Set(data.review.map((t) => t.id));
    const openOb = new Set((data.obligations || []).map((o) => "ob:" + o.id));
    Object.keys(done).forEach((k) => { if (!open.has(k) && !openOb.has(k)) delete done[k]; }); localStorage.setItem(ANS, JSON.stringify(done));
    const items = data.review;
    const obs = data.obligations || [], obDone = answered();
    const obHtml = obs.length ? `<h2>Letters to confirm</h2><p class="fine">Read from the _Obligations folder. Approving updates the budget line from the date shown.</p><div class="list">${obs.map((o) => { const d = obDone["ob:" + o.id];
      return `<div class="item ob" data-ob="${esc(o.id)}"><div class="a"><span>${esc(o.line)} · ${esc(o.entity)}${o.property ? " / " + esc(o.property) : ""}</span><span class="num">${R(o.amount)}</span></div>
      <div class="b"><span>${esc(o.summary)}<br>${o.current != null ? `Was ${R(o.current)} · ` : ""}from ${esc(o.start)}${o.note ? " · " + esc(o.note) : ""}</span></div>
      ${d ? `<div class="b"><span class="pill Answered">${d === "approve" ? "Approved" : "Rejected"} – applied on the next run</span></div>`
          : `<div class="obBtns"><button class="primary obYes">Approve</button><button class="ghost obNo">Reject</button></div>`}</div>`; }).join("")}</div>` : "";
    view.innerHTML = obHtml + `<h2${obs.length ? ' style="margin-top:26px"' : ""}>To review</h2><p class="fine">Tap a line to say what it was. Answers are applied on the next run; tick “always” to make a rule for next month too.</p>` +
      (items.length ? `<div class="list">${items.map((t) => { const a = done[t.id];
        return `<div class="item tap" data-id="${esc(t.id)}"><div class="a"><span>${esc(t.desc)}</span><span class="num ${sign(t.amount)}">${R(t.amount)}</span></div>
        <div class="b"><span>${esc(t.date)} · ${esc(acctLabel(t.account || ""))}${t.person && t.person !== acctOwner(t.account) ? " · by " + esc(t.person) : ""}</span>${a ? `<span class="pill Answered">Answered: ${esc(a.category)}</span>` : `<span class="pill ${esc(t.status)}">${esc(t.status)}</span>`}</div>
        <div class="answer" hidden></div></div>`; }).join("")}</div>`
        : `<div class="empty">Nothing waiting. Well done.</div>`) +
      `<h2 style="margin-top:26px">Recent</h2><div class="list">${data.recent.slice(0, 30).map((t) => `<div class="item"><div class="a"><span>${esc(t.desc)}</span><span class="num ${sign(t.amount)}">${R(t.amount)}</span></div>
        <div class="b"><span>${esc(t.date)} · ${esc(t.entity)} / ${esc(t.category)}</span><span>${esc(t.person || "")}</span></div></div>`).join("") || `<div class="empty">No transactions yet.</div>`}</div>`;
    view.querySelectorAll(".item.ob").forEach((el) => {
      const send = async (decision) => {
        try {
          const folder = await locateFolder(), id = el.dataset.ob;
          const msg = { type: "obligation", id, decision, by: account ? account.username : "", at: new Date().toISOString() };
          await graph(itemPath(folder, `${C.inbox}/obligation_${id}_${Date.now()}.json`) + ":/content", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(msg) });
          const d = answered(); d["ob:" + id] = decision; localStorage.setItem(ANS, JSON.stringify(d));
          toast(decision === "approve" ? "Approved – budget updated on the next run" : "Rejected"); review();
        } catch (err) { toast("Save failed: " + err.message, 4000); }
      };
      const y = el.querySelector(".obYes"), n = el.querySelector(".obNo");
      if (y) y.onclick = () => send("approve"); if (n) n.onclick = () => send("reject");
    });
    view.querySelectorAll(".item.tap").forEach((el) => el.querySelector(".a").onclick = el.querySelector(".b").onclick = () => openAnswer(el));
  }
  function openAnswer(el) {
    const box = el.querySelector(".answer");
    if (!box.hidden) { box.hidden = true; return; }
    view.querySelectorAll(".answer").forEach((b) => (b.hidden = true));
    const t = data.review.find((x) => x.id === el.dataset.id); if (!t) return;
    const carriers = [["S3RVE", "S3RVE", ""], ["Leon (personal or household)", "Household", "Leon"], ["Marzelle (personal or household)", "Household", "Marzelle"], ["Mansio", "Mansio", ""]];
    const guess = t.entity === "Household" ? (t.person === "Marzelle" ? 2 : 1) : t.entity === "Mansio" ? 3 : t.entity === "S3RVE" && t.category !== "Uncategorised" ? 0 : (t.person === "Marzelle" ? 2 : 1);
    box.innerHTML = `<div class="field"><label>Who carries it</label><select class="aWho">${carriers.map((c, i) => `<option value="${i}" ${i === guess ? "selected" : ""}>${esc(c[0])}</option>`).join("")}</select></div>
      <div class="field aPropF" hidden><label>Property</label><select class="aProp">${(data.properties || []).map((p) => `<option>${esc(p)}</option>`).join("")}</select></div>
      <div class="field"><label>Line</label><select class="aCat"></select></div>
      <div class="field"><label>Note (optional)</label><input class="aNote" type="text" maxlength="120" placeholder="e.g. birthday gift"></div>
      <label class="check"><input type="checkbox" class="aRule"> Always do this for <input class="aKw" type="text" value="${esc(suggestKeyword(t.desc))}"> on ${esc(t.account ? acctLabel(t.account) : "this account")}</label>
      <button class="primary aGo">Save answer</button>`;
    box.hidden = false;
    const fill = () => { const c = carriers[+box.querySelector(".aWho").value]; box.querySelector(".aPropF").hidden = c[1] !== "Mansio";
      const own = c[2] ? [`Personal – ${c[2]}`] : [];
      const cats = (data.categories || []).filter((k) => (k.entity === c[1] || k.entity === "All") && !/^Personal – /.test(k.name)).map((k) => k.name);
      const list = [...own, ...cats];
      box.querySelector(".aCat").innerHTML = list.map((n) => `<option ${n === t.category ? "selected" : ""}>${esc(n)}</option>`).join(""); };
    box.querySelector(".aWho").onchange = fill; fill();
    box.querySelector(".aGo").onclick = async (ev) => {
      ev.stopPropagation();
      const c = carriers[+box.querySelector(".aWho").value], cat = box.querySelector(".aCat").value;
      const msg = { type: "review", id: t.id, entity: c[1], person: c[2] || "", property: c[1] === "Mansio" ? box.querySelector(".aProp").value : "",
        category: cat, note: box.querySelector(".aNote").value.trim(),
        rule: box.querySelector(".aRule").checked ? { keyword: box.querySelector(".aKw").value.trim() } : null,
        by: account ? account.username : "", at: new Date().toISOString() };
      if (msg.rule && msg.rule.keyword.length < 3) { toast("Keyword needs at least 3 letters"); return; }
      const btn = box.querySelector(".aGo"); btn.disabled = true; btn.textContent = "Saving…";
      try {
        const folder = await locateFolder();
        await graph(itemPath(folder, `${C.inbox}/review_${t.id}_${Date.now()}.json`) + ":/content", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(msg) });
        const d = answered(); d[t.id] = { category: cat, at: msg.at }; localStorage.setItem(ANS, JSON.stringify(d));
        toast("Answer saved – applied on the next run"); review();
      } catch (err) { toast("Save failed: " + err.message, 4000); btn.disabled = false; btn.textContent = "Save answer"; }
    };
    box.onclick = (e) => e.stopPropagation();
  }

  // ---------------------------------------------------------------- add: slips + hours
  function add() {
    const ents = [["S3RVE", "S3RVE", ""], ["Leon (personal or household)", "Household", "Leon"], ["Marzelle (personal or household)", "Household", "Marzelle"], ["Mansio", "Mansio", ""]];
    const folders = data.slipFolders;
    const label = (f) => (f.category === "Uncategorised" ? "Other / not sure" : f.category.startsWith("Personal – ") ? "Personal – own use (clothing etc.)" : f.category) + (f.property ? ` – ${f.property}` : "");
    const active = data.months.map((m, i) => ({ ...m, i })).filter((m) => m.active);
    view.innerHTML = `<h2>Capture a slip</h2><div class="card">
      <div class="file-row"><label class="file-btn">Scan with camera<input type="file" id="slipCam" accept="image/*" capture="environment"></label>
      <label class="file-btn">Choose photo or PDF<input type="file" id="slipPick" accept="image/*,application/pdf"></label></div>
      <img id="slipPrev" class="preview" hidden alt="">
      <p class="fine" id="slipInfo"></p>
      <div class="field"><label>Who carries it</label><select id="slipEnt">${ents.map((e, i) => `<option value="${i}">${e[0]}</option>`).join("")}</select></div>
      <div class="field"><label>Budget line</label><select id="slipLine"></select></div>
      <div class="field"><label>Note (optional)</label><input type="text" id="slipNote" maxlength="40" placeholder="e.g. braai wood"></div>
      <button class="primary" id="slipGo" disabled>Upload slip</button>
      <p class="fine">Card 5655 purchases are S3RVE's (or Mansio's for Beethoven items). Leon / Marzelle: whoever paid. Your own things (clothes, personal items) go on Personal. The daily run reads the slip and matches it to the bank line.</p></div>
      <h2>Upload a bank statement</h2><div class="card">
      <div class="field"><label>Account</label><select id="stAcct">${data.balances.filter((b) => b.importFolder).map((b) => `<option value="${esc(b.importFolder)}">${esc(acctLabel(b.account))}</option>`).join("")}</select></div>
      <label class="file-btn">Choose CSV or PDF<input type="file" id="stFile" accept=".csv,text/csv,application/pdf,.pdf"></label>
      <p class="fine" id="stInfo">Export from your banking app for 1 Nov 2026 onwards. Overlapping dates are fine – duplicates are skipped.</p>
      <button class="primary" id="stGo" disabled>Upload statement</button></div>
      <h2>Log Axnosis hours</h2><div class="card">
      <div class="field"><label>Month</label><select id="hMonth">${active.map((m) => `<option value="${m.i}">${esc(m.label)}</option>`).join("")}</select></div>
      <div class="field"><label>Hours worked</label><input type="number" id="hHours" inputmode="decimal" min="0" max="400" step="0.5"></div>
      <div class="field"><label>Invoice number (optional)</label><input type="text" id="hInv" maxlength="20" placeholder="2027-005"></div>
      <div class="calc" id="hCalc">–</div>
      <button class="primary" id="hGo">Save hours</button>
      <p class="fine">Saved to the ledger's Hours sheet on the next daily run.</p></div>`;
    const entSel = $("#slipEnt"), lineSel = $("#slipLine");
    const fillLines = () => { const [, ent, per] = ents[+entSel.value];
      lineSel.innerHTML = folders.map((f, i) => ({ f, i })).filter((x) => x.f.entity === ent && (x.f.person || "") === per)
      .map((x) => `<option value="${x.i}">${esc(label(x.f))}</option>`).join(""); };
    entSel.onchange = fillLines; fillLines();
    let file = null, scanned = false;
    const onPick = async (e) => {
      const f0 = e.target.files[0] || null; e.target.value = "";
      if (!f0) return;
      let f = f0; scanned = false;
      if (f0.type.startsWith("image/") && window.PFScan) {
        const blob = await window.PFScan.open(f0);
        if (!blob) return;                       // cancelled
        f = new File([blob], "scan.jpg", { type: "image/jpeg" }); scanned = true;
      }
      file = f; $("#slipGo").disabled = false;
      const img = $("#slipPrev");
      if (file.type.startsWith("image/")) { img.src = URL.createObjectURL(file); img.hidden = false; } else img.hidden = true;
      $("#slipInfo").textContent = `${scanned ? "Scanned" : file.name} · ${(file.size / 1024).toFixed(0)} KB`;
    };
    $("#slipCam").onchange = onPick; $("#slipPick").onchange = onPick;
    $("#slipGo").onclick = async () => {
      const btn = $("#slipGo"); btn.disabled = true; btn.textContent = "Uploading…";
      try {
        const f = folders[+lineSel.value];
        let blob = file, ext = (file.name.split(".").pop() || "jpg").toLowerCase();
        if (file.type.startsWith("image/")) { blob = scanned ? file : await shrink(file); ext = "jpg"; }
        if (blob.size > 3.9 * 1024 * 1024) throw new Error("File is larger than 4 MB – take the photo again or use a smaller PDF.");
        const who = ((account && account.username) || "app").split("@")[0].replace(/[^A-Za-z0-9]/g, "");
        const note = $("#slipNote").value.trim().replace(/[^A-Za-z0-9 -]/g, "").replace(/\s+/g, "-").slice(0, 30);
        const stamp = new Date().toISOString().replace(/[-:]/g, "").slice(0, 15);
        const name = `${stamp}_${who}${note ? "_" + note : ""}.${ext}`;
        const folder = await locateFolder();
        await graph(itemPath(folder, `${f.folder}/${name}`) + ":/content", { method: "PUT", headers: { "Content-Type": blob.type || "application/octet-stream" }, body: blob });
        toast("Slip uploaded – it will be captured on the next run"); add();
      } catch (err) { toast("Upload failed: " + err.message, 4000); btn.disabled = false; btn.textContent = "Upload slip"; }
    };
    let stFile = null;
    $("#stFile").onchange = (e) => { stFile = e.target.files[0] || null; $("#stGo").disabled = !stFile;
      $("#stInfo").textContent = stFile ? `${stFile.name} · ${(stFile.size / 1024).toFixed(0)} KB` : ""; };
    $("#stGo").onclick = async () => {
      const btn = $("#stGo"); btn.disabled = true; btn.textContent = "Uploading…";
      try {
        if (stFile.size > 3.9 * 1024 * 1024) throw new Error("File is larger than 4 MB.");
        const ext = (stFile.name.split(".").pop() || "csv").toLowerCase().replace(/[^a-z]/g, "");
        const base = stFile.name.replace(/\.[^.]+$/, "").replace(/[^A-Za-z0-9_-]/g, "_").slice(0, 60);
        const stamp = new Date().toISOString().replace(/[-:]/g, "").slice(0, 15);
        const folder = await locateFolder();
        await graph(itemPath(folder, `${$("#stAcct").value}/${base}_${stamp}.${ext}`) + ":/content",
          { method: "PUT", headers: { "Content-Type": stFile.type || "text/csv" }, body: stFile });
        toast("Statement uploaded – imported on the next run"); add();
      } catch (err) { toast("Upload failed: " + err.message, 4000); btn.disabled = false; btn.textContent = "Upload statement"; }
    };
    const calc = () => { const i = +$("#hMonth").value, h = parseFloat($("#hHours").value);
      const rate = data.hours[i].rate; $("#hCalc").textContent = isNaN(h) ? `R${rate}/h` : `${h} h × R${rate} = ${R(h * rate)}`; };
    $("#hMonth").onchange = calc; $("#hHours").oninput = calc; calc();
    $("#hGo").onclick = async () => {
      const i = +$("#hMonth").value, h = parseFloat($("#hHours").value);
      if (isNaN(h) || h < 0 || h > 400) { toast("Enter the hours (0–400)"); return; }
      const msg = { type: "hours", month: data.months[i].key, hours: h, invoice: $("#hInv").value.trim(), by: account ? account.username : "", at: new Date().toISOString() };
      try {
        const folder = await locateFolder();
        const name = `${C.inbox}/hours_${msg.month}_${Date.now()}.json`;
        await graph(itemPath(folder, name) + ":/content", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(msg) });
        toast(`Saved ${h} h for ${data.months[i].label}`); $("#hHours").value = ""; calc();
      } catch (err) { toast("Save failed: " + err.message, 4000); }
    };
  }
  async function shrink(file, max = 1800, q = 0.82) {
    const img = await createImageBitmap(file).catch(() => null);
    if (!img) return file;
    const s = Math.min(1, max / Math.max(img.width, img.height));
    const c = document.createElement("canvas"); c.width = Math.round(img.width * s); c.height = Math.round(img.height * s);
    c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
    return await new Promise((r) => c.toBlob((b) => r(b || file), "image/jpeg", q));
  }

  // ---------------------------------------------------------------- wiring
  function wire() {
    $("#signinBtn").onclick = () => pca.loginRedirect({ scopes: C.scopes, prompt: "select_account" });
    document.querySelectorAll(".tabs button").forEach((b) => (b.onclick = () => { state.tab = b.dataset.tab; localStorage.setItem(LS.tab, state.tab); render(); }));
    $("#month").onchange = (e) => { state.month = +e.target.value; sessionStorage.setItem(LS.month, data.months[state.month].key); render(); };
    $("#menuBtn").onclick = () => { $("#who").textContent = account ? `Signed in as ${account.username}` : "";
      const f = JSON.parse(localStorage.getItem(LS.folder) || "null"); $("#where").textContent = f ? `Folder: ${f.how}` : ""; $("#menu").showModal(); };
    $("#closeMenu").onclick = () => $("#menu").close();
    $("#refreshBtn").onclick = async () => { $("#menu").close(); try { await loadData(true); } catch (e) { toast("Refresh failed: " + e.message, 4000); } };
    $("#relocateBtn").onclick = async () => { $("#menu").close(); try { await locateFolder(true); await loadData(true); } catch (e) { toast(e.message, 4000); } };
    $("#signoutBtn").onclick = async () => {
      Object.values(LS).forEach((k) => localStorage.removeItem(k));
      if ("caches" in window) (await caches.keys()).forEach((k) => caches.delete(k));
      await pca.logoutRedirect({ account, postLogoutRedirectUri: location.origin + "/" });
    };
  }

  async function start() {
    if ("serviceWorker" in navigator) navigator.serviceWorker.register("/sw.js").catch(() => {});
    if (!window.msal) { $("#signinMsg").textContent = "Sign-in library failed to load."; return; }
    if (C.clientId.startsWith("00000000")) { $("#signinMsg").textContent = "App not configured yet: add the Entra client ID to config.js."; }
    await initAuth(); wire();
    if (!account) return;
    $("#signin").innerHTML = `<p class="eyebrow">Loading</p><h1>One moment…</h1>`;
    const cached = localStorage.getItem(LS.data);
    if (cached) { data = JSON.parse(cached); afterData(); }
    try { await loadData(false); }
    catch (e) { if (!data) view.innerHTML = `<section class="signin"><h1>Couldn't load the books</h1><p class="fine">${esc(e.message)}</p><button class="primary" id="retryBtn">Try again</button></section>`;
        if (!data) $("#retryBtn").onclick = () => location.reload();
      else toast("Offline – showing the last saved figures", 3500); }
  }
  start();
})();
