// ตั้งค่าเว็บแอป Python Quest
// 1) วาง Web app URL ที่ได้จาก Apps Script (ลงท้ายด้วย /exec) ไว้ใน api
// 2) ใส่ชื่อวิชาหรือกลุ่มเรียนใน className (ไม่บังคับ) จะแสดงในหน้าลงทะเบียน
// ถ้า api เว้นว่าง เกมยังเล่นได้ แต่จะเก็บความคืบหน้าเฉพาะในเครื่อง และไม่มีตารางคะแนน
window.PQ_CONFIG = {
  api: "https://script.google.com/macros/s/AKfycbzIonAUzBWlOVXLpWbjO-5XILpx4eSmAfR6rUOCufoB-Ch3C4rfV8HxVQ4PDgkm5slL/exec",
  className: "Python Quest 2027",
};
