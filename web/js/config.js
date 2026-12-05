// ค่าตั้งต้นของแอป — แก้ไขได้ที่นี่ หรือในหน้า "ตั้งค่า" ของแอป (ค่าจากหน้าตั้งค่าจะถูกเก็บในเบราว์เซอร์และใช้แทนค่านี้)
window.APP_CONFIG = {
  // Application (client) ID จาก Microsoft Entra ID (Azure) App registration — ดูขั้นตอนใน README.md
  // ถ้าเว้นว่าง แอปจะทำงานใน "โหมดทดลอง" (เก็บข้อมูลในเบราว์เซอร์เท่านั้น)
  clientId: "",

  // "common" = รองรับทั้งบัญชี Microsoft ส่วนตัวและบัญชีองค์กร
  // ถ้าใช้เฉพาะบัญชีองค์กร ให้ใส่ Tenant ID หรือโดเมน เช่น "contoso.onmicrosoft.com"
  tenant: "common",

  // ที่อยู่ไฟล์ database ใน OneDrive ของผู้ที่ login (นับจาก root ของ OneDrive)
  filePath: "/ConstructionTracker/ConstructionTimelineDB.xlsx",

  // ถ้าทีมใช้ไฟล์เดียวกัน: ให้เจ้าของไฟล์ "แชร์" ไฟล์ (สิทธิ์แก้ไข) แล้วนำลิงก์มาใส่ที่นี่
  // เมื่อใส่ลิงก์นี้ แอปจะใช้ไฟล์ที่แชร์แทน filePath
  shareUrl: "",

  tableName: "Projects",
  worksheet: "Data",
};
