/* AAP išdavimo žurnalas: SharePoint sąrašai per Microsoft Graph. */
(function () {
  "use strict";

  const CFG = window.AAP_CONFIG;
  const SCOPES = ["User.Read", "Sites.ReadWrite.All"];
  const GRAPH = "https://graph.microsoft.com/v1.0";

  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  // ---------- Būsena ----------
  const state = {
    siteId: null,
    lists: {},      // key -> { id, cols: {logical: internalName} }
    people: [],     // {id, full, vardas, pavarde, skyrius, pareigos}
    aap: [],        // {id, name}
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

  // ---------- Graph ----------
  async function graph(path, options = {}) {
    const token = await getToken();
    const url = path.startsWith("http") ? path : GRAPH + path;
    const res = await fetch(url, {
      ...options,
      headers: { Authorization: "Bearer " + token, "Content-Type": "application/json", ...(options.headers || {}) },
    });
    if (res.status === 204) return null;
    const body = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error((body.error && body.error.message) || "Graph klaida " + res.status);
    return body;
  }

  async function getAll(path) {
    const out = [];
    let next = path;
    while (next) {
      const r = await graph(next);
      out.push(...r.value);
      next = r["@odata.nextLink"];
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

  async function setupSite() {
    const site = await graph(`/sites/${CFG.siteHostname}:${CFG.sitePath}`);
    state.siteId = site.id;
    const lists = await getAll(`/sites/${site.id}/lists?$select=id,name,displayName`);
    const wanted = {
      darbuotojai: { PilnasVardas: "Title", Vardas: null, Pavarde: null, Skyrius: null, Pareigos: null },
      aap: { Pavadinimas: "Title" },
      isdavimai: { Title: null, Darbuotojas: null, AAP: null, IsdavimoData: null, Kiekis: null },
    };
    for (const key of Object.keys(wanted)) {
      const name = CFG.lists[key];
      const l = lists.find((x) => x.displayName === name || x.name === name);
      if (!l) throw new Error(`SharePoint svetainėje nerastas sąrašas „${name}“.`);
      const cols = await getAll(`/sites/${site.id}/lists/${l.id}/columns?$select=name,displayName`);
      state.lists[key] = { id: l.id, cols: resolveCols(cols, wanted[key]) };
    }
  }

  const itemsPath = (key) => `/sites/${state.siteId}/lists/${state.lists[key].id}/items`;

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
      getAll(itemsPath("darbuotojai") + "?$expand=fields&$top=999"),
      getAll(itemsPath("aap") + "?$expand=fields&$top=999"),
      getAll(itemsPath("isdavimai") + "?$expand=fields&$top=999"),
    ]);
    state.people = people.map((it) => {
      const f = it.fields;
      const vardas = f[P.Vardas] || "", pavarde = f[P.Pavarde] || "";
      return {
        id: String(it.id), vardas, pavarde,
        full: f[P.PilnasVardas] || `${vardas} ${pavarde}`.trim(),
        skyrius: f[P.Skyrius] || "", pareigos: f[P.Pareigos] || "",
      };
    }).sort((a, b) => a.full.localeCompare(b.full, "lt"));
    state.aap = aap.map((it) => ({ id: String(it.id), name: it.fields[A.Pavadinimas] || "" }))
      .sort((a, b) => a.name.localeCompare(b.name, "lt"));
    state.issues = issues.map(issueFromItem);
    sortIssues();
  }

  function issueFromItem(it) {
    const I = state.lists.isdavimai.cols, f = it.fields;
    return {
      id: String(it.id),
      personId: String(f[I.Darbuotojas + "LookupId"] ?? ""),
      aapId: String(f[I.AAP + "LookupId"] ?? ""),
      date: toLocalYmd(f[I.IsdavimoData]),
      qty: Number(f[I.Kiekis] ?? 0),
      by: (it.createdBy && it.createdBy.user && it.createdBy.user.displayName) || "",
    };
  }
  const sortIssues = () => state.issues.sort((a, b) => b.date.localeCompare(a.date) || Number(b.id) - Number(a.id));

  const personById = (id) => state.people.find((p) => p.id === id);
  const aapById = (id) => state.aap.find((a) => a.id === id);
  const personLabel = (p) => [p.full, p.skyrius, p.pareigos].filter(Boolean).join(" – ");

  // ---------- Atvaizdavimas ----------
  function renderAll() {
    renderPeopleOptions();
    renderAapOptions();
    renderPeople();
    renderAap();
    renderLog();
    renderIssueHistory();
  }

  function renderPeopleOptions() {
    $("dl-people").innerHTML = state.people.map((p) => `<option value="${esc(personLabel(p))}">`).join("");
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
      state.aap.map((a) => `<option value="${a.id}"${a.id === selected ? " selected" : ""}>${esc(a.name)}</option>`).join("");
  }

  function renderAapOptions() {
    document.querySelectorAll("#issue-lines select").forEach((s) => { const v = s.value; s.innerHTML = aapOptions(v); });
    const cur = $("f-aap").value;
    $("f-aap").innerHTML = `<option value="">Visos</option>` + state.aap.map((a) => `<option value="${a.id}">${esc(a.name)}</option>`).join("");
    $("f-aap").value = cur;
  }

  function renderPeople() {
    const q = $("people-search").value.trim().toLowerCase();
    const counts = {};
    state.issues.forEach((i) => (counts[i.personId] = (counts[i.personId] || 0) + 1));
    const rows = state.people.filter((p) => !q || personLabel(p).toLowerCase().includes(q));
    $("people-body").innerHTML = rows.map((p) => `<tr>
        <td>${esc(p.full)}</td><td>${esc(p.skyrius)}</td><td>${esc(p.pareigos)}</td>
        <td class="num">${counts[p.id] || 0}</td>
        <td><button class="link" data-show-person="${p.id}">Rodyti išdavimus</button></td></tr>`).join("") ||
      `<tr><td colspan="5" class="muted">Nėra darbuotojų.</td></tr>`;
  }

  function renderAap() {
    const totals = {};
    state.issues.forEach((i) => (totals[i.aapId] = (totals[i.aapId] || 0) + i.qty));
    $("aap-body").innerHTML = state.aap.map((a) => `<tr><td>${esc(a.name)}</td><td class="num">${totals[a.id] || 0}</td></tr>`).join("") ||
      `<tr><td colspan="2" class="muted">Nėra AAP.</td></tr>`;
  }

  function filteredIssues() {
    const q = $("f-person").value.trim().toLowerCase();
    const dept = $("f-dept").value, aap = $("f-aap").value, from = $("f-from").value, to = $("f-to").value;
    return state.issues.filter((i) => {
      const p = personById(i.personId) || {};
      if (q && !(p.full || "").toLowerCase().includes(q)) return false;
      if (dept && p.skyrius !== dept) return false;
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
        <td><button class="link" data-filter-person="${esc(p.full)}">${esc(p.full)}</button></td>
        <td>${esc(p.skyrius)}</td><td>${esc(p.pareigos)}</td><td>${esc(a.name)}</td>
        <td class="num">${i.qty}</td><td>${esc(i.by)}</td>
        <td><button class="del" title="Ištrinti įrašą" data-del-issue="${i.id}">✕</button></td></tr>`;
    }).join("") || `<tr><td colspan="8" class="muted">Įrašų nerasta.</td></tr>`;
  }

  function selectedPerson() {
    const v = $("issue-person").value;
    return state.people.find((p) => personLabel(p) === v) || null;
  }

  function renderIssueHistory() {
    const p = selectedPerson();
    $("issue-person-info").textContent = $("issue-person").value && !p ? "Darbuotojas nerastas. Pasirinkite iš sąrašo arba pridėkite skiltyje „Darbuotojai“." : "";
    if (!p) { $("issue-history").hidden = true; return; }
    const rows = state.issues.filter((i) => i.personId === p.id);
    $("issue-history").hidden = false;
    $("issue-history-body").innerHTML = rows.map((i) => `<tr><td>${i.date}</td><td>${esc((aapById(i.aapId) || {}).name)}</td><td class="num">${i.qty}</td><td>${esc(i.by)}</td></tr>`).join("") ||
      `<tr><td colspan="4" class="muted">Dar nieko neišduota.</td></tr>`;
  }

  function addIssueLine() {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td><select required>${aapOptions()}</select></td>
      <td class="num"><input type="number" min="1" step="1" value="1" required></td>
      <td><button type="button" class="del" title="Pašalinti eilutę">✕</button></td>`;
    tr.querySelector(".del").onclick = () => { if ($("issue-lines").children.length > 1) tr.remove(); };
    $("issue-lines").appendChild(tr);
  }

  // ---------- Veiksmai ----------
  async function submitIssue(e) {
    e.preventDefault();
    const p = selectedPerson();
    if (!p) return showStatus("Pasirinkite darbuotoją iš sąrašo.", true);
    const date = $("issue-date").value;
    const lines = [...$("issue-lines").children].map((tr) => ({
      aapId: tr.querySelector("select").value, qty: Number(tr.querySelector("input").value),
    }));
    if (lines.some((l) => !l.aapId || !(l.qty >= 1))) return showStatus("Kiekvienoje eilutėje pasirinkite AAP ir kiekį.", true);

    const btn = e.submitter; btn.disabled = true;
    const I = state.lists.isdavimai.cols;
    try {
      for (const l of lines) {
        const fields = {
          [I.Title]: `${p.full} – ${aapById(l.aapId).name}`,
          [I.Darbuotojas + "LookupId"]: p.id,
          [I.AAP + "LookupId"]: l.aapId,
          [I.IsdavimoData]: ymdToIso(date),
          [I.Kiekis]: l.qty,
        };
        const it = await graph(itemsPath("isdavimai"), { method: "POST", body: JSON.stringify({ fields }) });
        const rec = issueFromItem(it);
        if (!rec.personId) Object.assign(rec, { personId: p.id, aapId: l.aapId, date, qty: l.qty });
        state.issues.push(rec);
      }
      sortIssues();
      $("issue-lines").innerHTML = ""; addIssueLine();
      renderAll();
      showStatus(`Išduota: ${p.full}, ${lines.length} poz.`);
    } catch (err) {
      showStatus("Nepavyko išsaugoti: " + err.message, true);
    } finally { btn.disabled = false; }
  }

  async function submitPerson(e) {
    e.preventDefault();
    const f = new FormData(e.target);
    const vardas = f.get("vardas").trim(), pavarde = f.get("pavarde").trim();
    const full = `${vardas} ${pavarde}`;
    if (state.people.some((p) => p.full.toLowerCase() === full.toLowerCase()) &&
        !confirm(`Darbuotojas „${full}“ jau yra. Vis tiek pridėti?`)) return;
    const P = state.lists.darbuotojai.cols;
    const fields = { [P.PilnasVardas]: full, [P.Vardas]: vardas, [P.Pavarde]: pavarde, [P.Skyrius]: f.get("skyrius").trim(), [P.Pareigos]: f.get("pareigos").trim() };
    const btn = e.submitter; btn.disabled = true;
    try {
      const it = await graph(itemsPath("darbuotojai"), { method: "POST", body: JSON.stringify({ fields }) });
      state.people.push({ id: String(it.id), full, vardas, pavarde, skyrius: fields[P.Skyrius], pareigos: fields[P.Pareigos] });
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
    if (state.aap.some((a) => a.name.toLowerCase() === name.toLowerCase())) return showStatus(`AAP „${name}“ jau yra sąraše.`, true);
    const A = state.lists.aap.cols;
    const btn = e.submitter; btn.disabled = true;
    try {
      const it = await graph(itemsPath("aap"), { method: "POST", body: JSON.stringify({ fields: { [A.Pavadinimas]: name } }) });
      state.aap.push({ id: String(it.id), name });
      state.aap.sort((a, b) => a.name.localeCompare(b.name, "lt"));
      e.target.reset();
      renderAll();
      showStatus(`Pridėta AAP: ${name}`);
    } catch (err) {
      showStatus("Nepavyko pridėti: " + err.message, true);
    } finally { btn.disabled = false; }
  }

  async function deleteIssue(id) {
    const i = state.issues.find((x) => x.id === id);
    if (!i) return;
    const p = personById(i.personId) || {}, a = aapById(i.aapId) || {};
    if (!confirm(`Ištrinti įrašą: ${i.date}, ${p.full}, ${a.name}, ${i.qty} vnt.?`)) return;
    try {
      await graph(itemsPath("isdavimai") + "/" + id, { method: "DELETE" });
      state.issues = state.issues.filter((x) => x.id !== id);
      renderAll();
      showStatus("Įrašas ištrintas.");
    } catch (err) {
      showStatus("Nepavyko ištrinti: " + err.message, true);
    }
  }

  function exportCsv() {
    const head = ["Data", "Vardas, pavardė", "Skyrius", "Pareigos", "AAP", "Kiekis", "Išdavė"];
    const rows = filteredIssues().map((i) => {
      const p = personById(i.personId) || {}, a = aapById(i.aapId) || {};
      return [i.date, p.full, p.skyrius, p.pareigos, a.name, i.qty, i.by];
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
    $("btn-add-line").onclick = addIssueLine;
    $("issue-person").addEventListener("input", renderIssueHistory);
    $("people-search").addEventListener("input", renderPeople);
    ["f-person", "f-dept", "f-aap", "f-from", "f-to"].forEach((id) => $(id).addEventListener("input", renderLog));
    $("btn-clear-filters").onclick = () => {
      ["f-person", "f-dept", "f-aap", "f-from", "f-to"].forEach((id) => ($(id).value = ""));
      renderLog();
    };
    $("btn-export").onclick = exportCsv;
    document.addEventListener("click", (e) => {
      const t = e.target;
      if (t.dataset.filterPerson !== undefined) { $("f-person").value = t.dataset.filterPerson; renderLog(); }
      if (t.dataset.showPerson) {
        const p = personById(t.dataset.showPerson);
        ["f-dept", "f-aap", "f-from", "f-to"].forEach((id) => ($(id).value = ""));
        $("f-person").value = p ? p.full : "";
        switchTab("zurnalas"); renderLog();
      }
      if (t.dataset.delIssue) deleteIssue(t.dataset.delIssue);
    });
    $("issue-date").value = today();
    addIssueLine();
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
