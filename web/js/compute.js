// ตรรกะคำนวณ — เหมือนสูตรใน template Excel (และ tools/build_db.py)
// ค่าวันที่ภายในแอปเก็บเป็นสตริง "YYYY-MM-DD", "N/A" หรือ ""
(function () {
  const isDate = (v) => typeof v === "string" && /^\d{4}-\d{2}-\d{2}$/.test(v);
  const firstDate = (...vals) => vals.find(isDate) || "";
  const addDays = (iso, n) => {
    if (!isDate(iso)) return "";
    const d = new Date(iso + "T00:00:00Z");
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
  };
  const todayIso = () => {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  };
  const num = (v) => (typeof v === "number" && isFinite(v) ? v : 0);

  // ค่าที่แนะนำสำหรับ Pre-RWA / RAW 1 / RAW 2 (prefill แก้ไขได้)
  function prefill(r, key) {
    const go = firstDate(r.go_a, r.go_p);
    const offset = { pre_rwa_a: 30, raw1_a: 21, raw2_a: 7 }[key];
    return offset ? addDays(go, -offset) : "";
  }

  function computeAll(r) {
    r.capex_approved = num(r.capex_sf_approved) + num(r.capex_mall_impr_approved) + num(r.capex_mall_ext_approved);
    r.capex_actual = num(r.capex_actual_y26) + num(r.capex_actual_y27) + num(r.capex_actual_y28) + num(r.capex_actual_y29);

    // Final Layout / Perspective Target = SF RIC (Actual > Plan > Target) + 30 วัน
    r.final_layout_t = addDays(firstDate(r.sf_ric_a, r.sf_ric_p, r.sf_ric_t), 30);
    r.perspective_t = r.final_layout_t;
    // Phasing Target = Final Layout (Actual > Plan > Target) + 15 วัน
    r.phasing_t = addDays(firstDate(r.final_layout_a, r.final_layout_p, r.final_layout_t), 15);

    const go = firstDate(r.go_a, r.go_p, r.go_t);
    r.target_go = go ? Number(go.slice(0, 4)) : "";
    r.approve = isDate(r.mall_ric_a) && r.mall_ric_a <= todayIso() ? "Approved" : "No";

    const rules = [
      ["GO", ["go_a"]],
      ["Constart", ["mall_impr_start_a", "mall_ext_start_a", "sf_start_a"]],
      ["Bidding", ["bid_main_a"]],
      ["Pre-cons", ["phasing_a"]],
      ["RIC Approved", ["mall_ric_a"]],
      ["Study", ["study_a"]],
    ];
    r.status = "";
    for (const [st, keys] of rules) {
      if (keys.some((k) => isDate(r[k]))) { r.status = st; break; }
    }
    return r;
  }

  // สถานะของ milestone เพื่อแสดงสี: done / late-done / overdue / upcoming / na / none
  function milestoneState(r, ms) {
    const t = r[ms + "_t"], p = r[ms + "_p"], a = r[ms + "_a"];
    if (a === "N/A" || (t === "N/A" && p === "N/A")) return "na";
    const due = firstDate(p, t);
    // วันที่ Actual ที่ยังมาไม่ถึง (เช่น ค่า prefill) ถือว่ายังไม่เกิดขึ้น
    if (isDate(a) && a <= todayIso()) return due && a > due ? "late" : "done";
    if (isDate(a)) return "upcoming";
    if (due) return due < todayIso() ? "overdue" : "upcoming";
    return "none";
  }

  window.Compute = { isDate, firstDate, addDays, todayIso, computeAll, prefill, milestoneState };
})();
