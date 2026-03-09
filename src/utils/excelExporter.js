import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import { HEADER_COLORS } from './constants';

export const exportToExcel = async (data, title = 'Summary Report') => {
  if (!data) return;

  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Summary');

  // Title Row (User defined)
  const row1 = worksheet.addRow([title]);
  worksheet.mergeCells('A1:P1');
  row1.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEADER_COLORS.TITLE } };
  row1.getCell(1).font = { bold: true };
  row1.getCell(1).alignment = { horizontal: 'center' };

  // Category Headers
  worksheet.addRow(["Year", "Projects", "", "", "", "Units", "", "", "", "BHK", "", "", "", "Sold", ""]);
  worksheet.mergeCells('B2:E2');
  worksheet.mergeCells('F2:I2');
  worksheet.mergeCells('J2:N2');
  worksheet.mergeCells('O2:P2');

  // Sub-headers
  worksheet.addRow(["", "Affordable", "Mid", "Luxury", "Total", "Affordable", "Mid", "Luxury", "Total", "1 BHK", "2 BHK", "3 BHK", "4 / (+) BHK", "Total", "Numbers", "Percentages"]);

  const applyHeaderStyle = (cells, color) => {
    cells.forEach(c => {
      [2, 3].forEach(r => {
        const cell = worksheet.getRow(r).getCell(c);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: color } };
        cell.font = { bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });
    });
  };

  applyHeaderStyle([1], HEADER_COLORS.YEAR);
  applyHeaderStyle([2, 3, 4, 5], HEADER_COLORS.PROJECTS);
  applyHeaderStyle([6, 7, 8, 9], HEADER_COLORS.UNITS);
  applyHeaderStyle([10, 11, 12, 13, 14], HEADER_COLORS.BHK);
  applyHeaderStyle([15, 16], HEADER_COLORS.SOLD);

  // Data Rows
  data.forEach(row => {
    const percentageFormatted = Math.round(row.sold.Percentages * 100) + "%";
    const newRow = worksheet.addRow([
      row.year,
      row.projects.Affordable, row.projects.Mid, row.projects.Luxury, row.projects.Total,
      row.units.Affordable, row.units.Mid, row.units.Luxury, row.units.Total,
      row.bhk['1 BHK'], row.bhk['2 BHK'], row.bhk['3 BHK'], row.bhk['4 / (+) BHK'], row.bhk.Total,
      row.sold.Numbers, percentageFormatted
    ]);
    if (row.year === 'Total') newRow.font = { bold: true };
  });

  // Global Styles: Borders and Alignment
  worksheet.eachRow({ includeEmpty: true }, (row) => {
    row.eachCell({ includeEmpty: true }, (cell) => {
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
      cell.alignment = cell.alignment || { horizontal: 'center', vertical: 'middle' };
    });
  });

  worksheet.columns.forEach(column => { column.width = 12; });

  const buffer = await workbook.xlsx.writeBuffer();
  // Save with the user-defined title as filename
  const filename = title ? `${title}.xlsx` : "summary_report.xlsx";
  saveAs(new Blob([buffer]), filename);
};
