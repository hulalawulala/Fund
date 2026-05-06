const XLSX = require('xlsx');
const fs = require('fs');

const data = [
  { Date: '2023-01-10', 'Fund Name': 'Tech Growth Fund', Status: 'Buy', Units: 1500, Amount: '$15,000.00' },
  { Date: '2023-02-15', 'Fund Name': 'Global Equity', Status: 'Buy', Units: 800, Amount: '$8,000.00' },
  { Date: '2023-03-20', 'Fund Name': 'Tech Growth Fund', Status: 'Sell', Units: 500, Amount: '$5,500.00' }, // Normal sell
  // Switch example: Sell 1000 units of Tech Growth, Buy 1000 units of Emerging Markets on different date
  { Date: '2023-04-10', 'Fund Name': 'Tech Growth Fund', Status: 'Sell', Units: 1000, Amount: '$11,000.00' },
  { Date: '2023-04-12', 'Fund Name': 'Emerging Markets', Status: 'Buy', Units: 1000, Amount: '$10,500.00' },
  { Date: '2023-05-05', 'Fund Name': 'Dividend Yield', Status: 'Buy', Units: 2000, Amount: '$20,000.00' },
  { Date: '2023-06-15', 'Fund Name': 'Global Equity', Status: 'Sell', Units: 800, Amount: '$8,500.00' }, // Sold all
];

const worksheet = XLSX.utils.json_to_sheet(data);
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, 'Transactions');

XLSX.writeFile(workbook, 'sample_transactions.xlsx');
console.log('Created sample_transactions.xlsx successfully.');
