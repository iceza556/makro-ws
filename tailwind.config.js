// โทนสีของเว็บ: ลดความสดจากสีมาตรฐานของ Tailwind (แก้ตรงนี้แล้วสร้าง vendor/tailwind.css ใหม่)
// สีที่ไม่อยู่ในนี้ (เช่น slate) ใช้ค่ามาตรฐาน ส่วนสีแถบแอปต้องแก้ใน index.html, manifest.webmanifest และ icons/ ให้ตรงกับ amber 600
const colors = {
  red: { 50: '#fcf3f3', 100: '#f8e4e4', 200: '#f4cece', 300: '#edadad', 500: '#d7615b', 600: '#c44d44', 700: '#a53e36', 800: '#88342f' },
  blue: { 50: '#f1f6fc', 100: '#dfeaf8', 200: '#c6daf4', 300: '#a1c4ec', 500: '#5486d8', 600: '#3e6bca', 700: '#3159b7', 800: '#2c4895' },
  emerald: { 50: '#effcf6', 100: '#daf7e8', 200: '#b9eed4', 300: '#90e0bd', 500: '#57b289', 600: '#44906f', 700: '#35735b', 800: '#2a5b49' },
  amber: { 50: '#fefbef', 100: '#fbf3d4', 200: '#f6e6a7', 300: '#f2d57f', 500: '#da9c50', 600: '#bd783f', 700: '#9a562f', 800: '#7b4225' },
};
module.exports = { content: ['./index.html'], theme: { extend: { colors } } };
