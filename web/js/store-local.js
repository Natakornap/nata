// Backend โหมดทดลอง: เก็บข้อมูลไว้ใน localStorage ของเบราว์เซอร์ (ไม่เชื่อม OneDrive)
(function () {
  const KEY = "ctt.demo.records";
  // ถ้าเบราว์เซอร์ไม่อนุญาต localStorage จะเก็บในหน่วยความจำแทน (หายเมื่อรีเฟรช)
  let memory = null;
  const read = () => {
    let raw = null;
    try { raw = localStorage.getItem(KEY); } catch (_) { raw = memory; }
    if (raw === null || raw === undefined) return window.DEMO_SEED ? JSON.parse(JSON.stringify(window.DEMO_SEED)) : [];
    return JSON.parse(raw);
  };
  const write = (rows) => {
    const raw = JSON.stringify(rows);
    try { localStorage.setItem(KEY, raw); } catch (_) { memory = raw; }
  };

  class LocalStore {
    get label() { return "โหมดทดลอง (เก็บในเบราว์เซอร์นี้เท่านั้น)"; }
    async connect() { return true; }
    async list() { return read(); }
    async add(rec) { const rows = read(); rows.push(rec); write(rows); return rec; }
    async update(rec, expectedUpdatedAt) {
      const rows = read();
      const i = rows.findIndex((r) => r.id === rec.id);
      if (i < 0) throw new Error("ไม่พบรายการนี้ (อาจถูกลบไปแล้ว)");
      if (expectedUpdatedAt !== undefined && rows[i].updated_at !== expectedUpdatedAt) {
        const e = new Error("conflict"); e.conflict = rows[i]; throw e;
      }
      rows[i] = rec; write(rows); return rec;
    }
    async remove(id) { write(read().filter((r) => r.id !== id)); }
    async replaceAll(recs) { write(recs); }
  }
  window.LocalStore = LocalStore;
})();
