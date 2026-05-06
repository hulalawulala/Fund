const XLSX = require('xlsx');

try {
  const workbook = XLSX.readFile('C:\\Users\\zerow\\Downloads\\Book1.xlsx');
  const firstSheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[firstSheetName];
  const rawJson = XLSX.utils.sheet_to_json(worksheet, { raw: false });
  
  let totalBuy = 0;
  let totalDiv = 0;
  
  rawJson.forEach(row => {
    const type = row['Order Type'];
    const amount = parseFloat((row['Invested Amount'] || row['Sale Proceeds'] || '0').replace(/[^0-9.-]+/g, ""));
    
    if (type === 'Buy') totalBuy += amount;
    if (type === 'Div-Reinvest') totalDiv += amount;
  });

  console.log("Total Buy Amount:", totalBuy);
  console.log("Total Div-Reinvest Amount:", totalDiv);
  console.log("Sum:", totalBuy + totalDiv);

} catch (e) {
  console.error(e);
}
