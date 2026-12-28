// สร้างไฟล์ Excel ทดสอบ (ข้อมูลสมมติทั้งหมด ไม่ใช่ราคาจริง)
const XLSX = require('../vendor/xlsx.full.min.js');
const H = ['หมวด', 'รหัส Makro', 'รหัส Wholesale', 'รายการ', 'ยี่ห้อ', 'ขนาด', 'ราคา Makro', 'ราคา Go Wholesale', 'ราคาเดิม', 'หมายเหตุ', 'สั่งจริง'];
// [หมวด, mk, gw, ชื่อ, ยี่ห้อ, ขนาด, M, W, ref, note, shop]
const round1 = [
  ['ของแห้ง', 1001, 2001, 'น้ำมันพืช', 'ยี่ห้อA', '1 ล.', 48, 55, null, '', ''],
  ['', 1002, 2002, 'น้ำตาลทราย', 'ยี่ห้อB', '1 กก.', 30, 28, null, '', ''],
  ['', 1003, '-', 'ข้าวสาร', 'ยี่ห้อC', '5 กก.', 150, null, null, '', ''],
  ['', '-', 2004, 'ไข่ไก่', '-', 'แผง', null, 120, null, '', ''],
  ['', 1005, 2005, 'ซอสหอย', 'ยี่ห้อE', '500 กรัม', 40, 40, null, '', ''],
  ['ของสด', 1006, 2006, 'พริกแห้ง', '', 'กก.ละ', 99, 7, null, 'ตรวจขนาด', ''],
  ['', '', '', 'ผักชีตลาด', '', 'กก.', null, null, 85, '', 'ตลาด'],
  ['', 1008, 2008, 'สินค้าเลิกขาย', '', '1 ชิ้น', 10, 11, null, '', ''],
];
const round2 = round1.filter(r => r[3] !== 'สินค้าเลิกขาย').map(r => r.slice());
round2[0][6] = 50;   // น้ำมันพืช Makro 48 -> 50
round2[1][7] = 27;   // น้ำตาลทราย GoWholesale 28 -> 27
const sheet = rows => XLSX.utils.aoa_to_sheet([['ตารางราคาประจำสัปดาห์'], H, ...rows]);
const catalog = XLSX.utils.aoa_to_sheet([['รายการบรรจุภัณฑ์ (บรรจุภัณฑ์)'], ['Item', 'ยี่ห้อ', 'ขนาด', 'ราคา'], ['แก้ว 16oz', '-', '50 ใบ/ลัง', '109-149 บาท'], ['ถุงหิ้ว', '', '1 แพ็ค', 35]]);
function book(r2){
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet(round1), '24.11.69');
  XLSX.utils.book_append_sheet(wb, sheet(r2), '1.12.69');
  XLSX.utils.book_append_sheet(wb, catalog, 'บรรจุภัณฑ์');
  return wb;
}
const out = process.argv[2] || require('path').join(__dirname, 'data');
require('fs').mkdirSync(out, { recursive: true });
require('fs').writeFileSync(out + '/prices-v1.xlsx', XLSX.write(book(round2), {type:'buffer', bookType:'xlsx'}));
require('fs').writeFileSync(out + '/prices-v2.xlsx', XLSX.write(book(round2.filter(r => r[3] !== 'น้ำตาลทราย')), {type:'buffer', bookType:'xlsx'}));   // v2: น้ำตาลทรายหายไป
console.log('ok');
