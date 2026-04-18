const XLSX = require('xlsx');

const data = [
  {
    fullName: "Ali Valiyev",
    username: "ali_valiyev_001",
    password: "StrongPass123!",
    docType: "passport",
    birthDate: "2000-12-05",
    documentSeries: "AB",
    documentNumber: "123456789"
  },
  {
    fullName: "Vali Karima",
    username: "vali_karima_002",
    password: "StrongPass456!",
    docType: "metric",
    birthDate: "2004-12-28",
    documentSeries: "I-FR",
    documentNumber: "123456789"
  },
  {
    fullName: "Aziz Ahmedov",
    username: "aziz_ahmedov",
    password: "SecurePass789!",
    docType: "passport",
    birthDate: "1998-05-15",
    documentSeries: "AA",
    documentNumber: "9876543"
  }
];

const ws = XLSX.utils.json_to_sheet(data);
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, "Users");

ws['!cols'] = [
  { wch: 20 }, // fullName
  { wch: 20 }, // username
  { wch: 18 }, // password
  { wch: 10 }, // docType
  { wch: 12 }, // birthDate
  { wch: 12 }, // documentSeries
  { wch: 15 }, // documentNumber
];

XLSX.writeFile(wb, "./template/template.xlsx");
console.log("Template created with " + data.length + " rows");