(function () {
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const SETTINGS_KEY = "ctt.settings";
  const STATUS_ORDER = ["Study", "RIC Approved", "Pre-cons", "Bidding", "Constart", "GO", ""];
  const PART = { t: "Target", p: "Plan", a: "Actual" };
  const STATE_LABEL = { done: "เสร็จตามแผน", late: "เสร็จล่าช้า", overdue: "เลยกำหนด", upcoming: "รอดำเนินการ", na: "N/A", none: "" };

  const state = {
    schema: null, fields: {}, settings: null, store: null, msal: null, account: null,
    records: [], sort: { key: "store_no", dir: 1 }, editing: null, original: null, tab: "general",
  };

  // ---------- utils ----------
  function toast(msg, kind = "") {
    const t = $("#toast");
    t.textContent = msg; t.className = "toast show " + kind;
    clearTimeout(t._h); t._h = setTimeout(() => (t.className = "toast"), kind === "error" ? 7000 : 3000);
  }
  // กล่องยืนยันในหน้าเว็บ (แทน window.confirm ซึ่งบางเบราว์เซอร์/iframe บล็อก)
  function askConfirm(message) {
    return new Promise((resolve) => {
      const dlg = $("#confirmDlg");
      $("#confirmMsg").textContent = message;
      dlg.returnValue = "";
      dlg.addEventListener("close", () => resolve(dlg.returnValue === "ok"), { once: true });
      dlg.showModal();
    });
  }
  async function busy(text, fn) {
    $("#busyText").textContent = text; $("#busy").hidden = false;
    try { return await fn(); } finally { $("#busy").hidden = true; }
  }
  const fmtDate = (v) => {
    if (!Compute.isDate(v)) return v || "";
    const [y, m, d] = v.split("-");
    return `${+d} ${["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][+m - 1]} ${y.slice(2)}`;
  };
  const fmtNum = (v) => (typeof v === "number" ? v.toLocaleString("en-US", { maximumFractionDigits: 2 }) : v || "");
  const fmtPct = (v) => (typeof v === "number" ? (v * 100).toFixed(1).replace(/\.0$/, "") + "%" : v || "");
  const nowIso = () => new Date().toISOString().slice(0, 19);

  // ---------- settings ----------
  function loadSettings() {
    let saved = {};
    try { saved = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}"); } catch (_) {}
    return Object.assign({}, window.APP_CONFIG, saved);
  }

  // ---------- auth ----------
  function scopes() {
    return ["User.Read", state.settings.shareUrl ? "Files.ReadWrite.All" : "Files.ReadWrite"];
  }
  async function initMsal() {
    if (!window.msal) throw new Error("โหลดไลบรารี Microsoft Authentication (MSAL) ไม่สำเร็จ — ตรวจสอบอินเทอร์เน็ต");
    state.msal = new msal.PublicClientApplication({
      auth: {
        clientId: state.settings.clientId.trim(),
        authority: "https://login.microsoftonline.com/" + (state.settings.tenant || "common").trim(),
        redirectUri: location.origin + location.pathname,
      },
      cache: { cacheLocation: "localStorage" },
    });
    const res = await state.msal.handleRedirectPromise();
    state.account = (res && res.account) || state.msal.getAllAccounts()[0] || null;
  }
  async function getToken() {
    const req = { scopes: scopes(), account: state.account };
    try {
      return (await state.msal.acquireTokenSilent(req)).accessToken;
    } catch (e) {
      const r = await state.msal.acquireTokenPopup(req);
      state.account = r.account;
      return r.accessToken;
    }
  }
  async function signIn() {
    try {
      const r = await state.msal.loginPopup({ scopes: scopes(), prompt: "select_account" });
      state.account = r.account;
      await connect();
    } catch (e) {
      if (e && /popup/i.test(e.errorCode || e.message)) {
        return state.msal.loginRedirect({ scopes: scopes() });
      }
      toast("เข้าสู่ระบบไม่สำเร็จ: " + (e.message || e), "error");
    }
  }
  async function signOut() {
    const acc = state.account;
    state.account = null;
    await state.msal.logoutPopup({ account: acc }).catch(() => {});
    state.records = [];
    renderAuth(); render();
  }

  function renderAuth() {
    const online = !!state.settings.clientId;
    $("#btnSignIn").hidden = !online || !!state.account;
    $("#btnSignOut").hidden = !online || !state.account;
    $("#userName").textContent = state.account ? state.account.name || state.account.username : "";
    $("#btnAdd").disabled = online && !state.account;
    $("#btnRefresh").disabled = online && !state.account;
  }
  function banner(html, kind = "info") {
    const b = $("#banner");
    if (!html) { b.hidden = true; return; }
    b.innerHTML = html; b.className = "banner " + kind; b.hidden = false;
  }

  // ---------- data ----------
  async function connect() {
    renderAuth();
    const s = state.settings;
    if (!s.clientId) {
      state.store = new LocalStore();
      banner("<b>โหมดทดลอง</b> — ข้อมูลถูกเก็บไว้ในเบราว์เซอร์นี้เท่านั้น ยังไม่ได้เชื่อม OneDrive. ไปที่ <a href='#' data-open-settings>ตั้งค่า</a> เพื่อใส่ Client ID", "warn");
      $("#backendLabel").textContent = state.store.label;
      return reload();
    }
    banner("");
    state.store = new GraphStore({ schema: state.schema, settings: s, getToken });
    $("#backendLabel").textContent = state.store.label;
    if (!state.account) {
      banner("กรุณา <b>เข้าสู่ระบบ Microsoft</b> เพื่ออ่าน/บันทึกข้อมูลใน OneDrive", "info");
      render();
      return;
    }
    try {
      const found = await busy("กำลังเชื่อมต่อ OneDrive…", () => state.store.connect());
      if (!found) {
        if (s.shareUrl) throw new Error("ไม่พบไฟล์จากลิงก์แชร์ หรือคุณไม่มีสิทธิ์เข้าถึง");
        $("#createDbPath").textContent = s.filePath;
        const dlg = $("#createDb");
        dlg.returnValue = ""; dlg.showModal();
        dlg.addEventListener("close", async () => {
          if (dlg.returnValue !== "create") { banner("ยังไม่มีไฟล์ database — กดรีเฟรชเมื่ออัปโหลดไฟล์แล้ว", "warn"); return; }
          try {
            await busy("กำลังสร้างไฟล์ database ใน OneDrive…", () => state.store.createDatabase());
            toast("สร้างไฟล์ database แล้ว", "ok");
            await reload();
          } catch (e) { banner("สร้างไฟล์ไม่สำเร็จ: " + esc(e.message), "error"); }
        }, { once: true });
        return;
      }
      await reload();
    } catch (e) {
      banner("เชื่อมต่อ OneDrive ไม่สำเร็จ: " + esc(e.message), "error");
    }
  }

  async function reload() {
    try {
      state.records = await busy("กำลังโหลดข้อมูล…", () => state.store.list());
      if (state.store.lastMissing && state.store.lastMissing.length) {
        banner(`ไฟล์ database ขาดคอลัมน์ ${state.store.lastMissing.length} คอลัมน์ (เช่น "${esc(state.store.lastMissing[0])}") — ข้อมูลช่องเหล่านั้นจะไม่ถูกบันทึก`, "warn");
      }
      render();
    } catch (e) {
      banner("โหลดข้อมูลไม่สำเร็จ: " + esc(e.message), "error");
    }
  }

  // ---------- list ----------
  function nextMilestone(r) {
    for (const ms of state.schema.milestones) {
      const st = Compute.milestoneState(r, ms.key);
      if (st === "overdue" || st === "upcoming") {
        return { ms, st, due: Compute.firstDate(r[ms.key + "_p"], r[ms.key + "_t"]) };
      }
    }
    return null;
  }
  const isLate = (r) => state.schema.milestones.some((ms) => Compute.milestoneState(r, ms.key) === "overdue");

  function filtered() {
    const q = $("#q").value.trim().toLowerCase();
    const st = $("#fStatus").value, pm = $("#fPm").value, late = $("#fLate").checked;
    const { key, dir } = state.sort;
    return state.records
      .filter((r) => !q || [r.store_no, r.store_name, r.pm_name, r.project_code].some((v) => String(v ?? "").toLowerCase().includes(q)))
      .filter((r) => !st || (st === "-" ? !r.status : r.status === st))
      .filter((r) => !pm || r.pm_name === pm)
      .filter((r) => !late || isLate(r))
      .sort((a, b) => {
        let x = a[key] ?? "", y = b[key] ?? "";
        if (key === "status") { x = STATUS_ORDER.indexOf(x); y = STATUS_ORDER.indexOf(y); }
        if (typeof x === "number" && typeof y === "number") return (x - y) * dir;
        return String(x).localeCompare(String(y), "th", { numeric: true }) * dir;
      });
  }

  function render() {
    // ตัวกรอง
    const pms = [...new Set(state.records.map((r) => r.pm_name).filter(Boolean))].sort();
    const fPm = $("#fPm"), cur = fPm.value;
    fPm.innerHTML = `<option value="">ทุก PM</option>` + pms.map((p) => `<option ${p === cur ? "selected" : ""}>${esc(p)}</option>`).join("");
    $("#pmList").innerHTML = pms.map((p) => `<option value="${esc(p)}">`).join("");
    const fSt = $("#fStatus"), curSt = fSt.value;
    fSt.innerHTML = `<option value="">ทุกสถานะ</option>` + STATUS_ORDER.filter(Boolean).map((s) => `<option ${s === curSt ? "selected" : ""}>${s}</option>`).join("") + `<option value="-" ${curSt === "-" ? "selected" : ""}>(ยังไม่มีสถานะ)</option>`;

    // สรุป
    const count = (s) => state.records.filter((r) => (r.status || "") === s).length;
    const late = state.records.filter(isLate).length;
    $("#summary").innerHTML =
      `<button class="stat" data-filter=""><span>ทั้งหมด</span><b>${state.records.length}</b></button>` +
      STATUS_ORDER.filter(Boolean).map((s) => `<button class="stat" data-filter="${s}"><span><i class="dot st-${s.replace(/\s/g, "")}"></i>${s}</span><b>${count(s)}</b></button>`).join("") +
      `<button class="stat alert" data-late><span>มีงานเลยกำหนด</span><b>${late}</b></button>`;

    // ตาราง
    const rows = filtered();
    $$("#grid th[data-sort]").forEach((th) => th.classList.toggle("sorted", th.dataset.sort === state.sort.key) || th.setAttribute("aria-sort", th.dataset.sort === state.sort.key ? (state.sort.dir > 0 ? "ascending" : "descending") : "none"));
    $("#grid tbody").innerHTML = rows.map((r) => {
      const nm = nextMilestone(r);
      const pa = typeof r.progress_actual === "number" ? r.progress_actual : null;
      const pt = typeof r.progress_target === "number" ? r.progress_target : null;
      return `<tr data-id="${esc(r.id)}" tabindex="0">
        <td class="mono">${esc(r.store_no)}</td>
        <td><b>${esc(r.store_name)}</b>${r.scope ? `<div class="muted small">${esc(r.scope)}</div>` : ""}</td>
        <td>${esc(r.pm_name)}</td>
        <td>${r.status ? `<span class="badge st-${r.status.replace(/\s/g, "")}">${esc(r.status)}</span>` : `<span class="muted">—</span>`}</td>
        <td class="mono">${esc(r.target_go)}</td>
        <td>${r.approve === "Approved" ? `<span class="ok-text">Approved</span>` : `<span class="muted">No</span>`}</td>
        <td>${pa !== null || pt !== null ? `<div class="prog" title="Actual ${fmtPct(pa)} / Target ${fmtPct(pt)}"><div class="bar"><i style="width:${Math.min(100, (pa || 0) * 100)}%"></i>${pt !== null ? `<u style="left:${Math.min(100, pt * 100)}%"></u>` : ""}</div><span>${fmtPct(pa ?? r.progress_actual)}</span></div>` : `<span class="muted">${esc(r.progress_actual)}</span>`}</td>
        <td>${nm ? `<span class="ms ${nm.st}">${esc(nm.ms.label)}<small>${fmtDate(nm.due)}</small></span>` : `<span class="muted">—</span>`}</td>
        <td class="muted small">${esc((r.updated_at || "").replace("T", " ").slice(0, 16))}<div>${esc(r.updated_by)}</div></td>
      </tr>`;
    }).join("");
    const empty = $("#empty");
    empty.hidden = rows.length > 0;
    empty.innerHTML = state.records.length ? "ไม่พบรายการที่ตรงกับตัวกรอง" :
      (state.settings.clientId && !state.account) ? "เข้าสู่ระบบเพื่อดูข้อมูล" : "ยังไม่มีข้อมูล — กด <b>+ เพิ่มสาขา</b> เพื่อเริ่มต้น";
  }

  // ---------- editor ----------
  function dateCell(key, value, { locked = false, placeholder = "" } = {}) {
    const na = value === "N/A";
    if (locked) {
      return `<div class="dcell locked" title="คำนวณจากสูตรอัตโนมัติ"><span>${fmtDate(value) || "—"}</span><em>สูตร</em></div>`;
    }
    return `<div class="dcell ${na ? "is-na" : ""}" data-key="${key}">
      <input type="date" name="${key}" value="${Compute.isDate(value) ? value : ""}" ${na ? "disabled" : ""} aria-label="${esc(state.fields[key].header)}">
      ${placeholder && !value ? `<small class="hint" data-suggest="${placeholder}">แนะนำ ${fmtDate(placeholder)} ↵</small>` : ""}
      <button type="button" class="na-toggle" data-na="${key}" aria-pressed="${na}" title="ไม่มีกิจกรรมนี้">N/A</button>
    </div>`;
  }

  function fieldInput(f, r) {
    const v = r[f.key] ?? "";
    const owner = f.owner ? `<em class="owner">${esc(f.owner)}</em>` : "";
    if (f.type === "computed") {
      const shown = f.format === "number" ? fmtNum(v) : v;
      return `<div class="field computed"><span class="lbl">${esc(f.header)} <em class="owner">สูตร</em></span><output data-out="${f.key}">${esc(shown) || "—"}</output></div>`;
    }
    if (f.type === "textarea") {
      return `<label class="field wide"><span class="lbl">${esc(f.header)}</span><textarea name="${f.key}" rows="5">${esc(v)}</textarea></label>`;
    }
    if (f.type === "number" || f.type === "percent") {
      const na = v === "N/A";
      const shown = typeof v === "number" ? (f.type === "percent" ? +(v * 100).toFixed(4) : v) : "";
      return `<label class="field"><span class="lbl">${esc(f.header)} ${owner}</span>
        <div class="num ${na ? "is-na" : ""}" data-key="${f.key}"><input type="number" step="any" name="${f.key}" value="${shown}" ${na ? "disabled" : ""}>${f.type === "percent" ? "<span class='unit'>%</span>" : ""}
        <button type="button" class="na-toggle" data-na="${f.key}" aria-pressed="${na}">N/A</button></div></label>`;
    }
    return `<label class="field"><span class="lbl">${esc(f.header)}${f.required ? " *" : ""} ${owner}</span>
      <input type="text" name="${f.key}" value="${esc(v)}" ${f.required ? "required" : ""} ${f.suggest ? 'list="pmList"' : ""}></label>`;
  }

  function renderEditorBody() {
    const r = state.editing, g = state.tab;
    const fields = state.schema.fields.filter((f) => f.group === g && !f.milestone);
    let html = "";
    if (fields.length) html += `<div class="fields">${fields.map((f) => fieldInput(f, r)).join("")}</div>`;
    const mss = state.schema.milestones.filter((m) => m.group === g);
    if (mss.length) {
      html += `<table class="ms-table"><thead><tr><th>Milestone</th><th>Target</th><th>Plan</th><th>Actual</th><th></th></tr></thead><tbody>` +
        mss.map((m) => {
          const st = Compute.milestoneState(r, m.key);
          const cells = ["t", "p", "a"].map((p) => {
            if (!m.parts.includes(p)) return `<td class="muted center empty-part">—</td>`;
            const f = state.fields[`${m.key}_${p}`];
            const suggest = f.prefill ? Compute.prefill(r, f.key) : "";
            return `<td data-label="${PART[p]}">${dateCell(f.key, r[f.key] ?? "", { locked: !!f.locked, placeholder: suggest })}</td>`;
          }).join("");
          return `<tr><th scope="row">${esc(m.label)}<div class="muted small">ผู้กรอก: ${esc(m.owner)}</div></th>${cells}<td class="ms-state">${st !== "none" ? `<span class="ms ${st}">${STATE_LABEL[st]}</span>` : ""}</td></tr>`;
        }).join("") + `</tbody></table>`;
    }
    $("#edBody").innerHTML = html;
    $$("#edTabs button").forEach((b) => b.setAttribute("aria-selected", b.dataset.tab === g));
  }

  function renderPills() {
    const r = state.editing;
    $("#edPills").innerHTML =
      `<span class="pill">${r.status ? `<span class="badge st-${r.status.replace(/\s/g, "")}">${esc(r.status)}</span>` : "ยังไม่มีสถานะ"}</span>` +
      `<span class="pill">Target GO&nbsp;<b>${esc(r.target_go) || "—"}</b></span>` +
      `<span class="pill">${r.approve === "Approved" ? "<b class='ok-text'>Approved</b>" : "Approve: No"}</span>`;
    $$("#edBody output[data-out]").forEach((o) => {
      const f = state.fields[o.dataset.out], v = r[o.dataset.out];
      o.textContent = (f.format === "number" ? fmtNum(v) : v) || "—";
    });
  }

  function openEditor(rec) {
    const isNew = !rec;
    state.original = rec ? { ...rec } : null;
    state.editing = rec ? { ...rec } : { id: crypto.randomUUID() };
    Compute.computeAll(state.editing);
    state.tab = "general";
    $("#edTitle").textContent = isNew ? "เพิ่มสาขา" : `${rec.store_no ?? ""} · ${rec.store_name ?? ""}`;
    $("#edSub").textContent = isNew ? "กรอกข้อมูลแล้วกดบันทึก — ช่องที่ไม่มีกิจกรรมให้กด N/A" : `PM: ${rec.pm_name || "-"} · Project code: ${rec.project_code || "-"}`;
    $("#edMeta").textContent = isNew ? "" : `แก้ไขล่าสุด ${(rec.updated_at || "").replace("T", " ").slice(0, 16)} โดย ${rec.updated_by || "-"}`;
    $("#btnDelete").hidden = isNew;
    $("#edTabs").innerHTML = state.schema.groups.map((g) => `<button type="button" role="tab" data-tab="${g.key}">${esc(g.title)}<small>${esc(g.subtitle)}</small></button>`).join("");
    renderEditorBody(); renderPills();
    $("#editor").showModal();
  }

  // อ่านค่าจาก input ที่เปลี่ยน → state.editing
  function onEditorInput(e) {
    const el = e.target;
    if (!el.name || !state.fields[el.name]) return;
    const f = state.fields[el.name], r = state.editing;
    const prevSuggest = { pre_rwa_a: Compute.prefill(r, "pre_rwa_a"), raw1_a: Compute.prefill(r, "raw1_a"), raw2_a: Compute.prefill(r, "raw2_a") };
    if (f.type === "number") r[f.key] = el.value === "" ? "" : +el.value;
    else if (f.type === "percent") r[f.key] = el.value === "" ? "" : +(+el.value / 100).toFixed(6);
    else r[f.key] = el.value;
    // ค่า prefill ของ Pre-RWA / RAW ตาม GO (ถ้ายังเป็นค่าที่แนะนำเดิม)
    if (f.key === "go_a" || f.key === "go_p") {
      for (const k of Object.keys(prevSuggest)) {
        if (r[k] && r[k] === prevSuggest[k]) r[k] = Compute.prefill(r, k);
      }
    }
    const before = JSON.stringify([r.final_layout_t, r.perspective_t, r.phasing_t, r.go_a, r.go_p]);
    Compute.computeAll(r);
    renderPills();
    if (f.type === "date" && (before !== JSON.stringify([r.final_layout_t, r.perspective_t, r.phasing_t, r.go_a, r.go_p]) || e.type === "change")) {
      const focus = document.activeElement && document.activeElement.name;
      renderEditorBody();
      if (focus) { const n = $(`#edBody [name="${focus}"]`); if (n) n.focus(); }
    }
  }

  function validate(r) {
    const miss = state.schema.fields.filter((f) => f.required && !String(r[f.key] ?? "").trim());
    if (miss.length) return "กรุณากรอก " + miss.map((f) => f.header).join(", ");
    const dup = state.records.find((x) => x.id !== r.id && String(x.store_no) === String(r.store_no) && String(x.store_name).trim() === String(r.store_name).trim());
    if (dup) return `มีสาขา ${r.store_no} · ${r.store_name} อยู่แล้ว (ถ้าเป็น 2 phase ให้ระบุ Phase ในชื่อสาขา)`;
    return "";
  }

  async function save() {
    const r = state.editing;
    for (const k of ["store_no", "store_name", "scope", "pm_name", "project_code"]) if (typeof r[k] === "string") r[k] = r[k].trim();
    if (/^\d+$/.test(r.store_no || "")) r.store_no = +r.store_no;
    const err = validate(r);
    if (err) { toast(err, "error"); state.tab = "general"; renderEditorBody(); return; }
    Compute.computeAll(r);
    const expected = state.original ? state.original.updated_at : undefined;
    r.updated_at = nowIso();
    r.updated_by = state.account ? state.account.name || state.account.username : "demo";
    try {
      await busy("กำลังบันทึก…", () => state.original ? state.store.update(r, expected) : state.store.add(r));
    } catch (e) {
      if (e.conflict) {
        const who = e.conflict.updated_by || "ผู้ใช้อื่น";
        if (!await askConfirm(`รายการนี้ถูกแก้ไขโดย ${who} เมื่อ ${(e.conflict.updated_at || "").replace("T", " ")} หลังจากที่คุณเปิดฟอร์ม\n\nกด OK เพื่อบันทึกทับข้อมูลของเขา หรือ Cancel เพื่อยกเลิกแล้วโหลดข้อมูลล่าสุด`)) {
          $("#editor").close(); await reload(); return;
        }
        try { await busy("กำลังบันทึก…", () => state.store.update(r)); } catch (e2) { toast("บันทึกไม่สำเร็จ: " + e2.message, "error"); return; }
      } else {
        toast("บันทึกไม่สำเร็จ: " + e.message, "error"); return;
      }
    }
    $("#editor").close();
    toast("บันทึกแล้ว", "ok");
    await reload();
  }

  async function removeCurrent() {
    const r = state.original;
    if (!r || !await askConfirm(`ลบ ${r.store_no} · ${r.store_name} ออกจาก database?\nการลบนี้ย้อนกลับไม่ได้ (ยกเว้นกู้จาก Version history ของไฟล์ใน OneDrive)`)) return;
    try {
      await busy("กำลังลบ…", () => state.store.remove(r.id));
      $("#editor").close(); toast("ลบแล้ว", "ok"); await reload();
    } catch (e) { toast("ลบไม่สำเร็จ: " + e.message, "error"); }
  }

  // ---------- export ----------
  function exportCsv() {
    const cols = state.schema.fields.filter((f) => f.type !== "meta" || f.key !== "id");
    const cell = (f, v) => {
      if (v === undefined || v === null) v = "";
      if (f.type === "percent" && typeof v === "number") v = v * 100 + "%";
      v = String(v);
      return /[",\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v;
    };
    const lines = [cols.map((f) => cell(f, f.header)).join(",")].concat(filtered().map((r) => cols.map((f) => cell(f, r[f.key])).join(",")));
    const blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `construction-timeline-${Compute.todayIso()}.csv`;
    a.click(); URL.revokeObjectURL(a.href);
  }

  // ---------- settings dialog ----------
  function openSettings() {
    const f = $("#settingsForm");
    for (const k of ["clientId", "tenant", "filePath", "shareUrl", "tableName", "worksheet"]) f.elements[k].value = state.settings[k] || "";
    $("#settings").returnValue = "";
    $("#settings").showModal();
  }

  // ---------- events ----------
  function bind() {
    $("#btnSignIn").onclick = signIn;
    $("#btnSignOut").onclick = signOut;
    $("#btnSettings").onclick = openSettings;
    $("#btnRefresh").onclick = () => (state.store ? reload() : connect());
    $("#btnAdd").onclick = () => openEditor(null);
    $("#btnExport").onclick = exportCsv;
    ["#q", "#fStatus", "#fPm", "#fLate"].forEach((s) => $(s).addEventListener("input", render));
    document.addEventListener("click", (e) => {
      if (e.target.closest("[data-open-settings]")) { e.preventDefault(); openSettings(); }
    });
    $("#summary").addEventListener("click", (e) => {
      const b = e.target.closest(".stat"); if (!b) return;
      if (b.hasAttribute("data-late")) { $("#fLate").checked = !$("#fLate").checked; }
      else { $("#fStatus").value = b.dataset.filter; $("#fLate").checked = false; }
      render();
    });
    $("#grid thead").addEventListener("click", (e) => {
      const th = e.target.closest("th[data-sort]"); if (!th) return;
      const k = th.dataset.sort;
      state.sort = { key: k, dir: state.sort.key === k ? -state.sort.dir : 1 };
      render();
    });
    const openRow = (e) => {
      const tr = e.target.closest("tr[data-id]"); if (!tr) return;
      openEditor(state.records.find((r) => r.id === tr.dataset.id));
    };
    $("#grid tbody").addEventListener("click", openRow);
    $("#grid tbody").addEventListener("keydown", (e) => { if (e.key === "Enter") openRow(e); });

    // editor
    $("#edTabs").addEventListener("click", (e) => {
      const b = e.target.closest("button[data-tab]"); if (!b) return;
      state.tab = b.dataset.tab; renderEditorBody();
    });
    $("#edBody").addEventListener("input", onEditorInput);
    $("#edBody").addEventListener("change", onEditorInput);
    $("#edBody").addEventListener("click", (e) => {
      const na = e.target.closest("[data-na]");
      if (na) {
        const k = na.dataset.na, r = state.editing;
        r[k] = r[k] === "N/A" ? "" : "N/A";
        Compute.computeAll(r); renderEditorBody(); renderPills();
        return;
      }
      const sug = e.target.closest("[data-suggest]");
      if (sug) {
        const k = sug.closest(".dcell").dataset.key;
        state.editing[k] = sug.dataset.suggest;
        renderEditorBody();
      }
    });
    $("#editorForm").addEventListener("submit", (e) => { e.preventDefault(); save(); });
    $$("#editor [data-close]").forEach((b) => (b.onclick = () => $("#editor").close()));
    $("#btnDelete").onclick = removeCurrent;

    // settings
    $("#settings").addEventListener("close", async () => {
      if ($("#settings").returnValue !== "save") return;
      const f = $("#settingsForm"), s = {};
      for (const k of ["clientId", "tenant", "filePath", "shareUrl", "tableName", "worksheet"]) s[k] = f.elements[k].value.trim();
      s.tenant = s.tenant || "common"; s.tableName = s.tableName || "Projects"; s.worksheet = s.worksheet || "Data";
      s.filePath = s.filePath || window.APP_CONFIG.filePath;
      try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(s)); } catch (_) { toast("เบราว์เซอร์นี้บันทึกการตั้งค่าไม่ได้ — ให้แก้ใน js/config.js แทน", "error"); return; }
      location.reload();
    });
    $("#btnResetDemo").onclick = async () => {
      if (!await askConfirm("ล้างข้อมูลทั้งหมดในโหมดทดลอง (เฉพาะในเบราว์เซอร์นี้)?")) return;
      try { localStorage.removeItem("ctt.demo.records"); } catch (_) {}
      location.reload();
    };
  }

  // ---------- boot ----------
  async function boot() {
    bind();
    try {
      state.schema = await (await fetch("schema.json")).json();
    } catch (e) {
      banner("โหลด schema.json ไม่สำเร็จ — ต้องเปิดผ่านเว็บเซิร์ฟเวอร์ (เช่น GitHub Pages หรือ python -m http.server) ไม่ใช่เปิดไฟล์ตรงๆ", "error");
      return;
    }
    state.fields = Object.fromEntries(state.schema.fields.map((f) => [f.key, f]));
    state.settings = loadSettings();
    if (state.settings.clientId) {
      try { await initMsal(); } catch (e) { banner(esc(e.message), "error"); renderAuth(); return; }
    }
    await connect();
  }
  if (document.readyState === "loading") window.addEventListener("DOMContentLoaded", boot);
  else boot();
})();
