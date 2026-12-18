/* AAP išdavimo žurnalas: SharePoint sąrašai per SharePoint REST API. */
(function () {
  "use strict";

  const CFG = window.AAP_CONFIG;
  const SITE = CFG.siteUrl.replace(/\/+$/, "");
  // Naudojami Entra ID suteikti SharePoint (delegated) leidimai.
  const SCOPES = [new URL(SITE).origin + "/.default"];

  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  // ---------- Būsena ----------
  const state = {
    lists: {},      // key -> { title, cols: {logical: internalName} }
    people: [],     // {id, full, vardas, pavarde, skyrius, pareigos}
    aap: [],        // {id, name}
    selectedId: null,
    cart: {},
    extra: new Set(),   // ne mėgstamos AAP, pridėtos iš paieškos
    issues: [],     // {id, personId, aapId, date (YYYY-MM-DD), qty, by}
  };

  // ---------- Pranešimai ----------
  let statusTimer;
  function showStatus(msg, isError) {
    const el = $("status");
    el.textContent = msg;
    el.className = isError ? "error" : "";
    el.hidden = false;
    clearTimeout(statusTimer);
    if (!isError) statusTimer = setTimeout(() => (el.hidden = true), 4000);
  }

  // ---------- Prisijungimas ----------
  const msalApp = new msal.PublicClientApplication({
    auth: {
      clientId: CFG.clientId,
      authority: "https://login.microsoftonline.com/" + CFG.tenantId,
      redirectUri: location.origin + location.pathname,
    },
    cache: { cacheLocation: "localStorage" },
  });

  async function getToken() {
    const account = msalApp.getActiveAccount();
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: SCOPES, account });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        await msalApp.acquireTokenRedirect({ scopes: SCOPES, account });
      }
      throw e;
    }
  }

  // ---------- SharePoint REST ----------
  async function api(path, options = {}) {
    const token = await getToken();
    const url = path.startsWith("http") ? path : SITE + "/_api" + path;
    const res = await fetch(url, {
      ...options,
      headers: {
        Authorization: "Bearer " + token,
        Accept: "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata",
        ...(options.headers || {}),
      },
    });
    if (res.status === 204) return null;
    const text = await res.text();
    const body = text ? JSON.parse(text) : {};
    if (!res.ok) {
      const m = body["odata.error"] && body["odata.error"].message;
      throw new Error((m && (m.value || m)) || "SharePoint klaida " + res.status);
    }
    return body;
  }

  async function getAll(path) {
    const out = [];
    let next = path;
    while (next) {
      const r = await api(next);
      out.push(...r.value);
      next = r["odata.nextLink"];
    }
    return out;
  }

  // Randa stulpelio vidinį pavadinimą pagal vidinį arba rodomą pavadinimą.
  function resolveCols(columns, wanted) {
    const map = {};
    for (const [logical, fallback] of Object.entries(wanted)) {
      const c = columns.find((x) => x.name === logical) ||
        columns.find((x) => (x.displayName || "").toLowerCase() === logical.toLowerCase()) ||
        (fallback && columns.find((x) => x.name === fallback));
      if (!c) throw new Error(`Sąraše nerastas stulpelis „${logical}“. Patikrinkite sąrašo struktūrą (README.md).`);
      map[logical] = c.name;
    }
    return map;
  }

  const listPath = (key) => `/web/lists/getbytitle('${encodeURIComponent(state.lists[key].title.replace(/'/g, "''"))}')`;
  const itemsPath = (key) => listPath(key) + "/items";

  async function setupSite() {
    const wanted = {
      darbuotojai: { Title: null, PilnasVardas: "Title", Vardas: null, Pavarde: null, Skyrius: null, Pareigos: null },
      aap: { Title: null, Pavadinimas: "Title" },
      isdavimai: { Title: null, Darbuotojas: null, AAP: null, IsdavimoData: null, Kiekis: null },
    };
    for (const key of Object.keys(wanted)) {
      state.lists[key] = { title: CFG.lists[key] };
      let cols;
      try {
        cols = await getAll(listPath(key) + "/fields?$filter=Hidden eq false&$select=InternalName,Title");
      } catch (e) {
        throw new Error(`Nepavyko atidaryti sąrašo „${CFG.lists[key]}“: ${e.message}`);
      }
      const mapped = cols.map((c) => ({ name: c.InternalName, displayName: c.Title }));
      state.lists[key].cols = resolveCols(mapped, wanted[key]);
      if (key !== "isdavimai") state.lists[key].cols.Aktyvus = await ensureActiveColumn(key, mapped);
      if (key === "darbuotojai") {
        const c = mapped.find((x) => x.name === "Imone" || /^[iį]mon[eė]$/i.test(x.displayName || ""));
        state.lists.darbuotojai.cols.Imone = c ? c.name : null;
      }
      if (key === "aap") {
        const fav = mapped.find((x) => x.name === "Megstama" || /^m[eė]gstama$/i.test(x.displayName || ""));
        state.lists.aap.cols.Megstama = fav ? fav.name : null;
      }
    }
  }

  // Trinant darbuotojai ir AAP tik pažymimi neaktyviais, kad žurnalo istorija liktų.
  async function ensureActiveColumn(key, cols) {
    const c = cols.find((x) => x.name === "Aktyvus" || x.displayName === "Aktyvus");
    if (c) return c.name;
    try {
      const f = await api(listPath(key) + "/fields", {
        method: "POST",
        headers: { Accept: "application/json;odata=verbose", "Content-Type": "application/json;odata=verbose" },
        body: JSON.stringify({ __metadata: { type: "SP.Field" }, Title: "Aktyvus", FieldTypeKind: 8, DefaultValue: "1" }),
      });
      return (f.d && f.d.InternalName) || "Aktyvus";
    } catch (e) {
      console.warn("Nepavyko sukurti stulpelio Aktyvus", e);
      return null;
    }
  }

  const isActive = (it, col) => !col || it[col] !== false;

  // ---------- Datos ----------
  // SharePoint datą be laiko saugo kaip vidurnaktį svetainės laiko juostoje; rodome vietine data.
  function toLocalYmd(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  function ymdToIso(ymd) {
    const [y, m, d] = ymd.split("-").map(Number);
    return new Date(y, m - 1, d).toISOString();
  }
  const today = () => toLocalYmd(new Date().toISOString());

  // ---------- Duomenų įkėlimas ----------
  async function loadAll() {
    const P = state.lists.darbuotojai.cols, A = state.lists.aap.cols, I = state.lists.isdavimai.cols;
    const [people, aap, issues] = await Promise.all([
      getAll(itemsPath("darbuotojai") + "?$top=5000"),
      getAll(itemsPath("aap") + "?$top=5000"),
      getAll(itemsPath("isdavimai") + "?$select=*,Author/Title&$expand=Author&$top=5000"),
    ]);
    state.people = people.map((it) => {
      const f = it;
      const vardas = f[P.Vardas] || "", pavarde = f[P.Pavarde] || "";
      return {
        id: String(it.Id), vardas, pavarde,
        full: f[P.PilnasVardas] || `${vardas} ${pavarde}`.trim(),
        skyrius: f[P.Skyrius] || "", pareigos: f[P.Pareigos] || "",
        imone: (P.Imone && f[P.Imone]) || "",
        active: isActive(it, P.Aktyvus),
      };
    }).sort((a, b) => a.full.localeCompare(b.full, "lt"));
    state.aap = aap.map((it) => ({
      id: String(it.Id), name: it[A.Pavadinimas] || it.Title || "", active: isActive(it, A.Aktyvus),
      fav: A.Megstama ? it[A.Megstama] === true : localFavs().includes(String(it.Id)),
    }))
      .sort((a, b) => a.name.localeCompare(b.name, "lt"));
    state.issues = issues.map(issueFromItem);
    // Peržvalgos stulpeliai SharePoint'e rodo Title, todėl jį užpildome, jei tuščias.
    fillTitles("darbuotojai", people, P.PilnasVardas, (it) => it[P.PilnasVardas] || `${it[P.Vardas] || ""} ${it[P.Pavarde] || ""}`.trim());
    fillTitles("aap", aap, A.Pavadinimas, (it) => it[A.Pavadinimas]);
    sortIssues();
  }

  function fillTitles(key, items, nameCol, getName) {
    if (nameCol === "Title") return;
    for (const it of items) {
      const name = getName(it);
      if (name && it.Title !== name) {
        api(itemsPath(key) + `(${Number(it.Id)})`, {
          method: "POST", headers: { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" }, body: JSON.stringify({ Title: name }),
        }).catch((e) => console.warn("Title atnaujinti nepavyko", e));
      }
    }
  }

  function issueFromItem(it) {
    const I = state.lists.isdavimai.cols, f = it;
    return {
      id: String(it.Id),
      personId: String(f[I.Darbuotojas + "Id"] ?? ""),
      aapId: String(f[I.AAP + "Id"] ?? ""),
      date: toLocalYmd(f[I.IsdavimoData]),
      qty: Number(f[I.Kiekis] ?? 0),
      by: (it.Author && it.Author.Title) || "",
    };
  }
  const sortIssues = () => state.issues.sort((a, b) => b.date.localeCompare(a.date) || Number(b.id) - Number(a.id));

  const me = () => { const a = msalApp.getActiveAccount(); return (a && (a.name || a.username)) || ""; };
  const activePeople = () => state.people.filter((p) => p.active);
  const activeAap = () => state.aap.filter((a) => a.active);
  const personById = (id) => state.people.find((p) => p.id === id);
  const aapById = (id) => state.aap.find((a) => a.id === id);
  const personLabel = (p) => [p.full, p.imone, p.skyrius, p.pareigos].filter(Boolean).join(" – ");
  const personMeta = (p) => [p.imone, p.skyrius, p.pareigos].filter(Boolean).join(" · ");
  const uniq = (arr) => [...new Set(arr.filter(Boolean))].sort((a, b) => a.localeCompare(b, "lt"));
  function fillSelect(id, values, allLabel) {
    const el = $(id), cur = el.value;
    el.innerHTML = `<option value="">${allLabel}</option>` + values.map((v) => `<option>${esc(v)}</option>`).join("");
    el.value = values.includes(cur) ? cur : "";
  }

  // ---------- Atvaizdavimas ----------
  function renderAll() {
    renderPeopleOptions();
    renderAapOptions();
    renderPeople();
    renderAap();
    renderLog();
    renderPicker();
    renderIssueHistory();
  }

  function renderPeopleOptions() {
    const curP = $("f-person").value;
    $("f-person").innerHTML = `<option value="">Visi</option>` + state.people.map((p) => `<option value="${p.id}">${esc(personLabel(p))}${p.active ? "" : " (ištrintas)"}</option>`).join("");
    $("f-person").value = curP;
    const companies = uniq(state.people.map((p) => p.imone));
    $("dl-companies").innerHTML = companies.map((d) => `<option value="${esc(d)}">`).join("");
    fillSelect("f-company", companies, "Visos");
    fillSelect("pick-company", uniq(activePeople().map((p) => p.imone)), "Visos įmonės");
    const depts = [...new Set(state.people.map((p) => p.skyrius).filter(Boolean))].sort((a, b) => a.localeCompare(b, "lt"));
    const positions = [...new Set(state.people.map((p) => p.pareigos).filter(Boolean))].sort((a, b) => a.localeCompare(b, "lt"));
    $("dl-depts").innerHTML = depts.map((d) => `<option value="${esc(d)}">`).join("");
    $("dl-positions").innerHTML = positions.map((d) => `<option value="${esc(d)}">`).join("");
    const cur = $("f-dept").value;
    $("f-dept").innerHTML = `<option value="">Visi</option>` + depts.map((d) => `<option>${esc(d)}</option>`).join("");
    $("f-dept").value = cur;
  }

  function aapOptions(selected) {
    return `<option value="">– pasirinkite –</option>` +
      activeAap().map((a) => `<option value="${a.id}"${a.id === selected ? " selected" : ""}>${esc(a.name)}</option>`).join("");
  }

  function renderAapOptions() {
    renderCart();
    const cur = $("f-aap").value;
    $("f-aap").innerHTML = `<option value="">Visos</option>` + state.aap.map((a) => `<option value="${a.id}">${esc(a.name)}${a.active ? "" : " (ištrinta)"}</option>`).join("");
    $("f-aap").value = cur;
  }

  function renderPeople() {
    const q = $("people-search").value.trim().toLowerCase();
    const counts = {};
    state.issues.forEach((i) => (counts[i.personId] = (counts[i.personId] || 0) + 1));
    const showDel = $("people-show-deleted").checked;
    const nDel = state.people.filter((p) => !p.active).length;
    $("people-deleted-count").textContent = nDel;
    const rows = (showDel ? state.people : activePeople()).filter((p) => !q || personLabel(p).toLowerCase().includes(q));
    $("people-body").innerHTML = rows.map((p) => !p.active ? `<tr class="inactive">
        <td>${esc(p.full)} <span class="muted">(ištrintas)</span></td><td>${esc(p.imone)}</td><td>${esc(p.skyrius)}</td><td>${esc(p.pareigos)}</td>
        <td class="num">${counts[p.id] || 0}</td>
        <td class="row-actions"><button class="link" data-restore-person="${p.id}">Grąžinti</button></td></tr>` : `<tr>
        <td>${esc(p.full)}</td><td>${esc(p.imone)}</td><td>${esc(p.skyrius)}</td><td>${esc(p.pareigos)}</td>
        <td class="num">${counts[p.id] || 0}</td>
        <td class="row-actions"><button class="link" data-show-person="${p.id}">Rodyti išdavimus</button>
          <button class="del" title="Ištrinti darbuotoją" data-del-person="${p.id}">✕</button></td></tr>`).join("") ||
      `<tr><td colspan="6" class="muted">Nėra darbuotojų.</td></tr>`;
  }

  function renderAap() {
    const totals = {};
    state.issues.forEach((i) => (totals[i.aapId] = (totals[i.aapId] || 0) + i.qty));
    $("aap-body").innerHTML = activeAap().map((a) => `<tr>
        <td class="star-cell"><button type="button" class="star${a.fav ? " on" : ""}" data-fav="${a.id}" title="Mėgstama">${a.fav ? "★" : "☆"}</button></td>
        <td>${esc(a.name)}</td><td class="num">${totals[a.id] || 0}</td>
        <td class="row-actions"><button class="del" title="Ištrinti AAP" data-del-aap="${a.id}">✕</button></td></tr>`).join("") ||
      `<tr><td colspan="4" class="muted">Nėra AAP.</td></tr>`;
  }

  function filteredIssues() {
    const person = $("f-person").value;
    const dept = $("f-dept").value, company = $("f-company").value, aap = $("f-aap").value, from = $("f-from").value, to = $("f-to").value;
    return state.issues.filter((i) => {
      const p = personById(i.personId) || {};
      if (person && i.personId !== person) return false;
      if (dept && p.skyrius !== dept) return false;
      if (company && p.imone !== company) return false;
      if (aap && i.aapId !== aap) return false;
      if (from && i.date < from) return false;
      if (to && i.date > to) return false;
      return true;
    });
  }

  function renderLog() {
    const rows = filteredIssues();
    const totalQty = rows.reduce((s, i) => s + i.qty, 0);
    $("log-count").textContent = `Įrašų: ${rows.length}, vienetų: ${totalQty}`;
    $("log-body").innerHTML = rows.map((i) => {
      const p = personById(i.personId) || { full: "(ištrintas)" }, a = aapById(i.aapId) || { name: "(ištrinta)" };
      return `<tr><td>${i.date}</td>
        <td><button class="link" data-filter-person="${esc(i.personId)}">${esc(p.full)}</button></td>
        <td>${esc(p.imone)}</td><td>${esc(p.skyrius)}</td><td>${esc(p.pareigos)}</td><td>${esc(a.name)}</td>
        <td class="num">${i.qty}</td><td>${esc(i.by)}</td>
        <td><button class="del" title="Ištrinti įrašą" data-del-issue="${i.id}">✕</button></td></tr>`;
    }).join("") || `<tr><td colspan="9" class="muted">Įrašų nerasta.</td></tr>`;
  }

  function selectedPerson() {
    const p = personById(state.selectedId);
    return p && p.active ? p : null;
  }

  function renderPicker() {
    const q = $("pick-search").value.trim().toLowerCase();
    const company = $("pick-company").value;
    const rows = activePeople().filter((p) => (!q || personLabel(p).toLowerCase().includes(q)) && (!company || p.imone === company));
    $("pick-list").innerHTML = rows.map((p) => `<li data-pick="${p.id}" class="${p.id === state.selectedId ? "active" : ""}">
        <strong>${esc(p.full)}</strong><span>${esc(personMeta(p))}</span></li>`).join("") ||
      `<li class="none">Nerasta. Naują darbuotoją pridėkite skiltyje „Darbuotojai“.</li>`;
  }

  function renderIssueHistory() {
    const p = selectedPerson();
    $("pick-empty").hidden = !!p;
    $("pick-detail").hidden = !p;
    if (!p) return;
    $("sel-name").textContent = p.full;
    $("sel-meta").textContent = personMeta(p) || " ";
    const rows = state.issues.filter((i) => i.personId === p.id);
    $("issue-history-body").innerHTML = rows.map((i) => `<tr><td>${i.date}</td><td>${esc((aapById(i.aapId) || {}).name)}</td><td class="num">${i.qty}</td><td>${esc(i.by)}</td></tr>`).join("") ||
      `<tr><td colspan="4" class="muted">Dar nieko neišduota.</td></tr>`;
  }

  // Pasirinktos AAP: aapId -> kiekis
  // Mėgstamos AAP: SharePoint stulpelis „Megstama“ (bendra visiems), jei jo nėra – šios naršyklės atmintis.
  const FAV_KEY = "aap-megstamos";
  const localFavs = () => { try { return JSON.parse(localStorage.getItem(FAV_KEY)) || []; } catch { return []; } };

  async function toggleFav(id) {
    const a = aapById(id);
    if (!a) return;
    const col = state.lists.aap.cols.Megstama;
    const fav = !a.fav;
    if (col) {
      try {
        await api(itemsPath("aap") + `(${Number(id)})`, {
          method: "POST", headers: { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" }, body: JSON.stringify({ [col]: fav }),
        });
      } catch (err) { return showStatus("Nepavyko pakeisti: " + err.message, true); }
    } else {
      const set = new Set(localFavs());
      fav ? set.add(id) : set.delete(id);
      localStorage.setItem(FAV_KEY, JSON.stringify([...set]));
    }
    a.fav = fav;
    if (!fav && state.cart[id]) state.extra.add(id);
    renderCart();
    renderAap();
  }

  function renderCart() {
    const cart = state.cart;
    for (const id of Object.keys(cart)) if (!activeAap().some((a) => a.id === id)) delete cart[id];
    const shown = activeAap().filter((a) => a.fav || state.extra.has(a.id) || cart[a.id]);
    $("aap-grid").innerHTML = shown.map((a) => {
      const q = cart[a.id] || 0;
      return `<div class="aap-tile${q ? " on" : ""}" data-tile="${a.id}">
        <span class="tile-top"><span class="aap-name">${esc(a.name)}</span>
          <button type="button" class="star${a.fav ? " on" : ""}" data-fav="${a.id}" title="${a.fav ? "Pašalinti iš mėgstamų" : "Pridėti prie mėgstamų"}">${a.fav ? "★" : "☆"}</button></span>
        <span class="qty">
          <button type="button" class="step" data-step="-1" data-id="${a.id}" ${q ? "" : "disabled"}>−</button>
          <input type="number" min="0" step="1" value="${q}" data-qty="${a.id}">
          <button type="button" class="step" data-step="1" data-id="${a.id}">+</button>
        </span></div>`;
    }).join("") || `<p class="muted">${activeAap().length ? "Mėgstamų AAP dar nėra. Raskite AAP paieškoje žemiau ir pažymėkite ☆." : "AAP sąrašas tuščias. Pridėkite skiltyje „AAP“."}</p>`;
    const items = Object.entries(cart).filter(([, q]) => q > 0);
    const units = items.reduce((s, [, q]) => s + q, 0);
    $("cart-summary").textContent = items.length ? `Pasirinkta: ${items.length} poz., ${units} vnt.` : "Nieko nepasirinkta";
    $("btn-issue").disabled = !items.length;
    renderSuggest();
  }

  // Paieška tarp visų AAP
  function suggestMatches() {
    const q = $("aap-search").value.trim().toLowerCase();
    return activeAap().filter((a) => !q || a.name.toLowerCase().includes(q));
  }
  function renderSuggest() {
    const box = $("aap-suggest");
    if (document.activeElement !== $("aap-search")) { box.hidden = true; return; }
    const list = suggestMatches().slice(0, 60);
    box.innerHTML = list.map((a) => `<li data-suggest="${a.id}">${esc(a.name)}${a.fav ? ' <span class="muted">★</span>' : ""}${state.cart[a.id] ? ` <span class="muted">(${state.cart[a.id]} pasirinkta)</span>` : ""}</li>`).join("") ||
      `<li class="none">Nerasta</li>`;
    box.hidden = false;
  }
  function pickSuggest(id) {
    state.extra.add(id);
    $("aap-search").value = "";
    $("aap-search").blur();
    setQty(id, (state.cart[id] || 0) + 1);
  }

  function setQty(id, q) {
    q = Math.max(0, Math.floor(Number(q) || 0));
    if (q) state.cart[id] = q; else delete state.cart[id];
    renderCart();
  }

  // ---------- Veiksmai ----------
  async function submitIssue(e) {
    e.preventDefault();
    const p = selectedPerson();
    if (!p) return showStatus("Pasirinkite darbuotoją kairėje.", true);
    const date = $("issue-date").value;
    const lines = Object.entries(state.cart).filter(([, q]) => q > 0).map(([aapId, qty]) => ({ aapId, qty }));
    if (!lines.length) return showStatus("Pasirinkite bent vieną AAP.", true);

    const btn = e.submitter; btn.disabled = true;
    const I = state.lists.isdavimai.cols;
    try {
      for (const l of lines) {
        const fields = {
          [I.Title]: `${p.full} – ${aapById(l.aapId).name}`,
          [I.Darbuotojas + "Id"]: Number(p.id),
          [I.AAP + "Id"]: Number(l.aapId),
          [I.IsdavimoData]: ymdToIso(date),
          [I.Kiekis]: l.qty,
        };
        const it = await api(itemsPath("isdavimai"), { method: "POST", body: JSON.stringify(fields) });
        state.issues.push({ id: String(it.Id), personId: p.id, aapId: l.aapId, date, qty: l.qty, by: me() });
        delete state.cart[l.aapId];
      }
      sortIssues();
      renderAll();
      showStatus(`Išduota: ${p.full}, ${lines.length} poz.`);
    } catch (err) {
      sortIssues(); renderAll();
      showStatus("Nepavyko išsaugoti: " + err.message, true);
    } finally { renderCart(); }
  }

  async function submitPerson(e) {
    e.preventDefault();
    const f = new FormData(e.target);
    const vardas = f.get("vardas").trim(), pavarde = f.get("pavarde").trim();
    const full = `${vardas} ${pavarde}`;
    const skyrius = f.get("skyrius").trim(), pareigos = f.get("pareigos").trim(), imone = f.get("imone").trim();
    const P0 = state.lists.darbuotojai.cols;
    if (imone && !P0.Imone) return showStatus("Sąraše „Darbuotojai“ nėra stulpelio „Imone“. Pridėkite jį SharePoint'e (Single line of text) ir perkraukite puslapį.", true);
    const same = state.people.filter((p) => p.full.toLowerCase() === full.toLowerCase());
    const deleted = same.find((p) => !p.active);
    if (deleted && !same.some((p) => p.active) &&
        confirm(`Darbuotojas „${full}“ anksčiau buvo ištrintas. Grąžinti jį į aktyvius (su ankstesne istorija)?`)) {
      return setActive("darbuotojai", deleted, true, e.target);
    }
    if (same.some((p) => p.active) && !confirm(`Darbuotojas „${full}“ jau yra. Vis tiek pridėti dar vieną?`)) return;
    if (!confirm(`Pridėti darbuotoją?\n\n${full}\nĮmonė: ${imone || "–"}\nSkyrius: ${skyrius || "–"}\nPareigos: ${pareigos || "–"}`)) return;
    const P = state.lists.darbuotojai.cols;
    const fields = { Title: full, [P.PilnasVardas]: full, [P.Vardas]: vardas, [P.Pavarde]: pavarde, [P.Skyrius]: skyrius, [P.Pareigos]: pareigos };
    if (P.Imone) fields[P.Imone] = imone;
    const btn = e.submitter; btn.disabled = true;
    try {
      const it = await api(itemsPath("darbuotojai"), { method: "POST", body: JSON.stringify(fields) });
      state.people.push({ id: String(it.Id), full, vardas, pavarde, skyrius, pareigos, imone, active: true });
      state.people.sort((a, b) => a.full.localeCompare(b.full, "lt"));
      e.target.reset();
      renderAll();
      showStatus(`Pridėtas darbuotojas: ${full}`);
    } catch (err) {
      showStatus("Nepavyko pridėti: " + err.message, true);
    } finally { btn.disabled = false; }
  }

  async function submitAap(e) {
    e.preventDefault();
    const name = new FormData(e.target).get("pavadinimas").trim();
    const same = state.aap.filter((a) => a.name.toLowerCase() === name.toLowerCase());
    if (same.some((a) => a.active)) return showStatus(`AAP „${name}“ jau yra sąraše.`, true);
    if (same.length) {
      if (confirm(`AAP „${name}“ anksčiau buvo ištrinta. Grąžinti ją į sąrašą?`)) setActive("aap", same[0], true, e.target);
      return;
    }
    if (!confirm(`Pridėti AAP „${name}“?`)) return;
    const A = state.lists.aap.cols;
    const btn = e.submitter; btn.disabled = true;
    try {
      const it = await api(itemsPath("aap"), { method: "POST", body: JSON.stringify({ Title: name, [A.Pavadinimas]: name }) });
      state.aap.push({ id: String(it.Id), name, active: true });
      state.aap.sort((a, b) => a.name.localeCompare(b.name, "lt"));
      e.target.reset();
      renderAll();
      showStatus(`Pridėta AAP: ${name}`);
    } catch (err) {
      showStatus("Nepavyko pridėti: " + err.message, true);
    } finally { btn.disabled = false; }
  }

  async function setActive(key, obj, active, form) {
    const col = state.lists[key].cols.Aktyvus;
    if (!col) {
      return showStatus(`Sąraše „${state.lists[key].title}“ nėra stulpelio „Aktyvus“. Pridėkite jį SharePoint'e (tipas Taip/Ne, numatytoji reikšmė Taip) ir perkraukite puslapį.`, true);
    }
    try {
      await api(itemsPath(key) + `(${Number(obj.id)})`, {
        method: "POST", headers: { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" }, body: JSON.stringify({ [col]: active }),
      });
      obj.active = active;
      if (!active && state.selectedId === obj.id) state.selectedId = null;
      if (form) form.reset();
      renderAll();
      const label = obj.full || obj.name;
      showStatus(active ? `Grąžinta: ${label}` : `Ištrinta: ${label}. Išdavimų istorija žurnale liko.`);
    } catch (err) {
      showStatus("Nepavyko: " + err.message, true);
    }
  }

  function deletePerson(id) {
    const p = personById(id);
    if (!p) return;
    const n = state.issues.filter((i) => i.personId === id).length;
    if (!confirm(`Ištrinti darbuotoją „${p.full}“?\n\nJis dings iš sąrašų, bet jo ${n} išdavimų įrašai žurnale liks.`)) return;
    setActive("darbuotojai", p, false);
  }

  function deleteAap(id) {
    const a = aapById(id);
    if (!a) return;
    if (!confirm(`Ištrinti AAP „${a.name}“?\n\nJos nebebus galima pasirinkti išduodant, bet ankstesni išdavimai žurnale liks.`)) return;
    setActive("aap", a, false);
  }

  async function deleteIssue(id) {
    const i = state.issues.find((x) => x.id === id);
    if (!i) return;
    const p = personById(i.personId) || {}, a = aapById(i.aapId) || {};
    if (!confirm(`Ištrinti įrašą: ${i.date}, ${p.full}, ${a.name}, ${i.qty} vnt.?`)) return;
    try {
      await api(itemsPath("isdavimai") + `(${Number(id)})`, { method: "POST", headers: { "X-HTTP-Method": "DELETE", "IF-MATCH": "*" } });
      state.issues = state.issues.filter((x) => x.id !== id);
      renderAll();
      showStatus("Įrašas ištrintas.");
    } catch (err) {
      showStatus("Nepavyko ištrinti: " + err.message, true);
    }
  }

  function exportCsv() {
    const head = ["Data", "Vardas, pavardė", "Įmonė", "Skyrius", "Pareigos", "AAP", "Kiekis", "Išdavė"];
    const rows = filteredIssues().map((i) => {
      const p = personById(i.personId) || {}, a = aapById(i.aapId) || {};
      return [i.date, p.full, p.imone, p.skyrius, p.pareigos, a.name, i.qty, i.by];
    });
    const csv = [head, ...rows].map((r) => r.map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";")).join("\r\n");
    const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `AAP_zurnalas_${today()}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
  }

  function switchTab(name) {
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("active", b.dataset.tab === name));
    document.querySelectorAll(".tab").forEach((s) => (s.hidden = s.id !== "tab-" + name));
  }

  function bindUi() {
    document.querySelectorAll("#tabs button").forEach((b) => (b.onclick = () => switchTab(b.dataset.tab)));
    $("form-issue").addEventListener("submit", submitIssue);
    $("form-person").addEventListener("submit", submitPerson);
    $("form-aap").addEventListener("submit", submitAap);
    $("btn-cart-clear").onclick = () => { state.cart = {}; state.extra.clear(); renderCart(); };
    $("aap-search").addEventListener("input", renderSuggest);
    $("aap-search").addEventListener("focus", renderSuggest);
    $("aap-search").addEventListener("blur", () => setTimeout(() => { if (document.activeElement !== $("aap-search")) $("aap-suggest").hidden = true; }, 150));
    $("aap-search").addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); const m = suggestMatches()[0]; if (m) pickSuggest(m.id); }
      if (e.key === "Escape") $("aap-search").blur();
    });
    $("aap-suggest").addEventListener("mousedown", (e) => {
      const li = e.target.closest("[data-suggest]");
      if (li) { e.preventDefault(); pickSuggest(li.dataset.suggest); }
    });
    $("aap-grid").addEventListener("change", (e) => { if (e.target.dataset.qty) setQty(e.target.dataset.qty, e.target.value); });
    $("pick-search").addEventListener("input", renderPicker);
    $("people-search").addEventListener("input", renderPeople);
    $("people-show-deleted").addEventListener("change", renderPeople);
    $("btn-reload").onclick = async () => {
      $("btn-reload").disabled = true;
      try { await loadAll(); renderAll(); showStatus("Duomenys atnaujinti."); }
      catch (err) { showStatus("Klaida: " + err.message, true); }
      finally { $("btn-reload").disabled = false; }
    };
    ["f-person", "f-company", "f-dept", "f-aap", "f-from", "f-to"].forEach((id) => $(id).addEventListener("input", renderLog));
    $("pick-company").addEventListener("input", renderPicker);
    $("btn-clear-filters").onclick = () => {
      ["f-person", "f-company", "f-dept", "f-aap", "f-from", "f-to"].forEach((id) => ($(id).value = ""));
      renderLog();
    };
    $("btn-export").onclick = exportCsv;
    document.addEventListener("click", (e) => {
      const t = e.target;
      if (t.dataset.filterPerson !== undefined) { $("f-person").value = t.dataset.filterPerson; renderLog(); }
      const li = t.closest && t.closest("[data-pick]");
      if (li) { state.selectedId = li.dataset.pick; state.cart = {}; state.extra.clear(); renderPicker(); renderIssueHistory(); renderCart(); }
      if (t.dataset.fav) toggleFav(t.dataset.fav);
      else if (t.dataset.step) setQty(t.dataset.id, (state.cart[t.dataset.id] || 0) + Number(t.dataset.step));
      else if (t.closest && t.closest("[data-tile]") && !t.closest(".qty") && !t.closest(".star")) {
        const id = t.closest("[data-tile]").dataset.tile;
        setQty(id, (state.cart[id] || 0) + 1);
      }
      if (t.dataset.showPerson) {
        const p = personById(t.dataset.showPerson);
        ["f-company", "f-dept", "f-aap", "f-from", "f-to"].forEach((id) => ($(id).value = ""));
        $("f-person").value = p ? p.id : "";
        switchTab("zurnalas"); renderLog();
      }
      if (t.dataset.delIssue) deleteIssue(t.dataset.delIssue);
      if (t.dataset.delPerson) deletePerson(t.dataset.delPerson);
      if (t.dataset.restorePerson) {
        const p = personById(t.dataset.restorePerson);
        if (p && confirm(`Grąžinti darbuotoją „${p.full}“ į aktyvius?`)) setActive("darbuotojai", p, true);
      }
      if (t.dataset.delAap) deleteAap(t.dataset.delAap);
    });
    $("issue-date").value = today();
    renderCart();
  }

  // ---------- Paleidimas ----------
  async function start() {
    $("btn-login").onclick = () => msalApp.loginRedirect({ scopes: SCOPES });
    $("btn-logout").onclick = () => msalApp.logoutRedirect({ account: msalApp.getActiveAccount() });

    await msalApp.initialize();
    const redirect = await msalApp.handleRedirectPromise();
    const account = (redirect && redirect.account) || msalApp.getAllAccounts()[0];
    if (!account) {
      $("login-view").hidden = false;
      $("btn-login").hidden = false;
      return;
    }
    msalApp.setActiveAccount(account);
    $("user-name").textContent = account.name || account.username;
    $("btn-logout").hidden = false;
    $("btn-reload").hidden = false;
    $("app-view").hidden = false;
    bindUi();
    showStatus("Įkeliami duomenys…");
    await setupSite();
    await loadAll();
    renderAll();
    $("status").hidden = true;
  }

  start().catch((err) => {
    console.error(err);
    showStatus("Klaida: " + err.message, true);
  });
})();
