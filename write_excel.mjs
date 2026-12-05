import fs from 'node:fs/promises';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [source, destination] = process.argv.slice(2);
if (!source || !destination) throw new Error('Usage: node write_excel.mjs input.json output.xlsx');
const data = JSON.parse(await fs.readFile(source, 'utf8'));
const workbook = Workbook.create();
const sheet = workbook.worksheets.add(data.sheet);
const rows = [data.headers, ...data.rows];
const last = rows.length;
const grid = sheet.getRange(`A1:R${last}`);
// Declare text columns before writes to retain 0003, UP/34/... and Hindi digits.
grid.setNumberFormat('@');
grid.values = rows.map(row => row.map(value => typeof value === 'string' && value.startsWith('=') ? "'" + value : value));
grid.format.font = { name: 'Nirmala UI', size: 10 };
grid.format.verticalAlignment = 'center';
grid.format.rowHeight = 20;
grid.format.horizontalAlignment = 'left';
const widths = {Page: 10, Data: 10, SerialNo: 12, LoksabhaName: 32, AssemblyName: 32,
  Booth: 85, Part: 10, Section: 32, Epic: 24, NirvachakName: 30, RelativeType: 18,
  RelativeName: 30, Age: 8, House: 16, Gender: 15, MobileNo: 18,
  NirvachakNameEng: 32, RelativeNameEng: 32};
data.headers.forEach((name, index) => {
  const range = sheet.getRangeByIndexes(0, index, last, 1);
  range.format.columnWidth = widths[name] ?? 24;
  if (['Age', 'SerialNo'].includes(name)) range.setNumberFormat('0');
});
sheet.getRange('A1:R1').format.fill = '#F2F2F2';
sheet.getRange('A1:R1').format.font.bold = true;
sheet.getRange('A1:R1').format.horizontalAlignment = 'center';
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(3);
sheet.showGridLines = false;
const table = sheet.tables.add(`A1:R${last}`, true, 'VoterRecords');
table.style = 'TableStyleLight1';
sheet.getRange('A1:R1').format.font.color = '#202020';
workbook.recalculate();
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(destination);
console.log(`Excel export: ${data.rows.length} rows, ${data.headers.length} exact template columns.`);
