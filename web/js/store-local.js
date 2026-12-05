// Backend โหมดทดลอง: เก็บข้อมูลไว้ใน localStorage ของเบราว์เซอร์ (ไม่เชื่อม OneDrive)
(function () {
  const KEY = "ctt.demo.records";
  const read = () => JSON.parse(localStorage.getItem(KEY) || "[]");
  const write = (rows) => localStorage.setItem(KEY, JSON.stringify(rows));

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
