// Backend OneDrive: อ่าน/เขียน Excel Table ผ่าน Microsoft Graph (Excel REST API)
(function () {
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const EPOCH = Date.UTC(1899, 11, 30);
  const FORMAT = { date: "yyyy-mm-dd", percent: "0.0%", number: "#,##0.00", meta: "@" };

  const colToNum = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const numToCol = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const isoToSerial = (iso) => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - EPOCH) / 86400000;
  const serialToIso = (n) => new Date(EPOCH + Math.round(n) * 86400000).toISOString().slice(0, 10);
  const shareId = (url) => "u!" + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");

  class GraphStore {
    constructor({ schema, settings, getToken }) {
      this.schema = schema;
      this.s = settings;
      this.getToken = getToken;
      this.base = null;
      this.byHeader = Object.fromEntries(schema.fields.map((f) => [f.header, f]));
    }

    get label() { return this.s.shareUrl ? "OneDrive (ไฟล์ที่แชร์)" : "OneDrive: " + this.s.filePath; }

    async call(method, path, body, { raw = false, contentType, retry = 3 } = {}) {
      const token = await this.getToken();
      const headers = { Authorization: "Bearer " + token };
      if (body !== undefined && !raw) headers["Content-Type"] = "application/json";
      if (contentType) headers["Content-Type"] = contentType;
      const res = await fetch(path.startsWith("http") ? path : GRAPH + path, {
        method, headers, body: body === undefined ? undefined : raw ? body : JSON.stringify(body),
      });
      if ((res.status === 429 || res.status === 503 || res.status === 504) && retry > 0) {
        const wait = (+res.headers.get("Retry-After") || 2) * 1000;
        await new Promise((r) => setTimeout(r, wait));
        return this.call(method, path, body, { raw, contentType, retry: retry - 1 });
      }
      if (!res.ok) {
        let msg = res.status + " " + res.statusText;
        try { const j = await res.json(); msg = (j.error && (j.error.message || j.error.code)) || msg; } catch (_) {}
        const e = new Error(msg); e.status = res.status; throw e;
      }
      return res.status === 204 ? null : res.json();
    }

    // หาไฟล์ database; คืน false ถ้าไม่พบ (ให้ UI เสนอสร้างไฟล์ใหม่)
    async connect() {
      try {
        if (this.s.shareUrl) {
          const it = await this.call("GET", `/shares/${shareId(this.s.shareUrl.trim())}/driveItem?$select=id,name,parentReference`);
          this.base = `/drives/${it.parentReference.driveId}/items/${it.id}`;
        } else {
          const it = await this.call("GET", `/me/drive/root:${encodeURI(this.normPath())}?$select=id,name`);
          this.base = `/me/drive/items/${it.id}`;
        }
      } catch (e) {
        if (e.status === 404) return false;
        throw e;
      }
      await this.call("GET", `${this.wb()}/tables/${encodeURIComponent(this.s.tableName)}?$select=name`);
      return true;
    }

    normPath() { const p = this.s.filePath.trim(); return p.startsWith("/") ? p : "/" + p; }
    wb() { return `${this.base}/workbook`; }
    tbl() { return `${this.wb()}/tables/${encodeURIComponent(this.s.tableName)}`; }

    // อัปโหลดไฟล์ database เปล่า (web/db/ConstructionTimelineDB.xlsx) ไปยัง OneDrive
    async createDatabase() {
      const buf = await (await fetch("db/ConstructionTimelineDB.xlsx")).arrayBuffer();
      await this.call("PUT", `/me/drive/root:${encodeURI(this.normPath())}:/content`, buf,
        { raw: true, contentType: "application/octet-stream" });
      return this.connect();
    }

    async snapshot() {
      const [head, body] = await Promise.all([
        this.call("GET", `${this.tbl()}/headerRowRange?$select=values`),
        this.call("GET", `${this.tbl()}/dataBodyRange?$select=address,values`),
      ]);
      const headers = head.values[0].map(String);
      const m = /^(?:'?(.+?)'?!)?\$?([A-Z]+)\$?(\d+)/.exec(body.address);
      const snap = { headers, sheet: m[1], startCol: colToNum(m[2]), startRow: +m[3], values: body.values };
      snap.idCol = headers.indexOf("ID");
      snap.updCol = headers.indexOf("Updated At");
      if (snap.idCol < 0) throw new Error(`ไม่พบคอลัมน์ "ID" ในตาราง ${this.s.tableName} — ไฟล์นี้ไม่ใช่ database ของแอป`);
      const missing = this.schema.fields.filter((f) => !headers.includes(f.header)).map((f) => f.header);
      snap.missing = missing;
      return snap;
    }

    fromRow(headers, row) {
      const r = {};
      headers.forEach((h, i) => {
        const f = this.byHeader[h];
        if (!f) return;
        let v = row[i];
        if (v === null || v === undefined) v = "";
        if (f.type === "date") {
          if (typeof v === "number") v = v > 0 ? serialToIso(v) : "";
          else v = String(v).trim();
        } else if (f.type === "number" || f.type === "percent") {
          if (typeof v === "string" && v.trim() !== "" && !isNaN(+v)) v = +v;
        } else if (f.type === "meta" || f.type === "text" || f.type === "textarea") {
          v = typeof v === "number" && f.key === "updated_at" ? new Date(EPOCH + v * 86400000).toISOString().slice(0, 19) : String(v);
        }
        r[f.key] = v;
      });
      return r;
    }

    toRow(headers, rec) {
      return headers.map((h) => {
        const f = this.byHeader[h];
        if (!f) return null; // คอลัมน์ที่ผู้ใช้เพิ่มเอง: ไม่แตะ
        let v = rec[f.key];
        if (v === undefined || v === null) return "";
        if (f.type === "date" && Compute.isDate(v)) return isoToSerial(v);
        if (typeof v === "string" && /^[=+@]/.test(v)) return "'" + v; // กันการตีความเป็นสูตร
        return v;
      });
    }

    rowAddress(snap, index) {
      const r = snap.startRow + index;
      return `${numToCol(snap.startCol)}${r}:${numToCol(snap.startCol + snap.headers.length - 1)}${r}`;
    }

    async writeRow(snap, index, rec) {
      const range = `${this.wb()}/worksheets/${encodeURIComponent(snap.sheet || this.s.worksheet)}/range(address='${this.rowAddress(snap, index)}')`;
      const values = this.toRow(snap.headers, rec);
      const formats = snap.headers.map((h) => { const f = this.byHeader[h]; return f ? FORMAT[f.format || f.type] || "General" : null; });
      // คอลัมน์ที่ไม่รู้จัก (null) ต้องคงค่าเดิมไว้
      const old = snap.values[index] || [];
      const keep = (arr, oldArr) => arr.map((v, i) => (v === null ? (oldArr ? oldArr[i] : "") : v));
      await this.call("PATCH", range, { numberFormat: [formats.map((v) => (v === null ? "General" : v))] });
      await this.call("PATCH", range, { values: [keep(values, old)] });
    }

    async list() {
      const snap = await this.snapshot();
      this.lastMissing = snap.missing;
      return snap.values.filter((row) => row[snap.idCol] !== "" && row[snap.idCol] !== null)
        .map((row) => this.fromRow(snap.headers, row));
    }

    async add(rec) {
      const snap = await this.snapshot();
      // ตารางว่างจะมีแถวเปล่า 1 แถว: ใช้แถวนั้นก่อน
      let index = snap.values.findIndex((row) => row.every((v) => v === "" || v === null));
      if (index < 0) {
        const res = await this.call("POST", `${this.tbl()}/rows/add`, { index: null, values: [snap.headers.map(() => "")] });
        index = res.index;
        snap.values[index] = snap.headers.map(() => "");
      }
      await this.writeRow(snap, index, rec);
      return rec;
    }

    findIndex(snap, id) {
      const i = snap.values.findIndex((row) => String(row[snap.idCol]) === id);
      if (i < 0) throw new Error("ไม่พบรายการนี้ในไฟล์ (อาจถูกลบไปแล้ว)");
      return i;
    }

    async update(rec, expectedUpdatedAt) {
      const snap = await this.snapshot();
      const i = this.findIndex(snap, rec.id);
      const current = this.fromRow(snap.headers, snap.values[i]);
      if (expectedUpdatedAt !== undefined && current.updated_at !== expectedUpdatedAt) {
        const e = new Error("conflict"); e.conflict = current; throw e;
      }
      await this.writeRow(snap, i, rec);
      return rec;
    }

    async remove(id) {
      const snap = await this.snapshot();
      const i = this.findIndex(snap, id);
      if (snap.values.length === 1) {
        await this.writeRow(snap, i, {});
        return;
      }
      const sheet = encodeURIComponent(snap.sheet || this.s.worksheet);
      await this.call("POST", `${this.wb()}/worksheets/${sheet}/range(address='${this.rowAddress(snap, i)}')/delete`, { shift: "Up" });
    }
  }

  window.GraphStore = GraphStore;
  window.GraphUtil = { isoToSerial, serialToIso, colToNum, numToCol, shareId };
})();
