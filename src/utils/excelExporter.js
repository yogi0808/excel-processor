import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import { HEADER_COLORS } from './constants';

export const exportToExcel = async (data, title = 'Summary Report') => {
  if (!data) return;

  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Summary');

  // Title Row (User defined)
  const row1 = worksheet.getRow(1);
  row1.getCell(1).value = title;
  worksheet.mergeCells('A1:P1');
  row1.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEADER_COLORS.TITLE } };
  row1.getCell(1).font = { bold: true };
  row1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

  // Category Headers (Row 2)
  const row2 = worksheet.getRow(2);
  row2.values = ["Year", "Projects", "", "", "", "Units", "", "", "", "BHK", "", "", "", "", "Sold", ""];
  
  // Sub-headers (Row 3)
  const row3 = worksheet.getRow(3);
  row3.values = ["", "Affordable", "Mid", "Luxury", "Total", "Affordable", "Mid", "Luxury", "Total", "1 BHK", "2 BHK", "3 BHK", "4 / (+) BHK", "Total", "Numbers", "Percentages"];

  // Merging Category Headers
  worksheet.mergeCells('A2:A3'); // Merge Year vertically
  worksheet.mergeCells('B2:E2'); // Projects
  worksheet.mergeCells('F2:I2'); // Units
  worksheet.mergeCells('J2:N2'); // BHK
  worksheet.mergeCells('O2:P2'); // Sold

  const applyHeaderStyle = (columns, color) => {
    columns.forEach(c => {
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
  const startDataRow = 4;
  let currentRow = 4;
  
  data.forEach(row => {
    // If it's the Total row, we inject formulas instead of values
    if (row.year === 'Total') {
      const totalRow = worksheet.getRow(currentRow);
      const lastDataRow = currentRow - 1;
      const colLetters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'];
      
      totalRow.getCell(1).value = 'Total';
      
      // SUM formulas for columns B (index 2) through O (index 15)
      for (let i = 1; i <= 14; i++) {
        const letter = colLetters[i];
        totalRow.getCell(i + 1).value = { formula: `SUM(${letter}${startDataRow}:${letter}${lastDataRow})` };
      }
      
      // Percentage formula for column P (index 16): Sold Numbers (O) / Total Units (I)
      const soldCol = colLetters[14]; // O
      const unitsCol = colLetters[8];  // I
      totalRow.getCell(16).value = { 
        formula: `IF(${unitsCol}${currentRow}>0, ${soldCol}${currentRow}/${unitsCol}${currentRow}, 0)` 
      };
      totalRow.getCell(16).numFmt = '0%';
      
      totalRow.font = { bold: true };
      return;
    }

    // Skip rows with 100% absorption
    const roundedPercentage = Math.round(row.sold.Percentages * 100);
    if (roundedPercentage === 100) return;

    const rowNum = currentRow;
    const newRow = worksheet.getRow(currentRow++);
    newRow.values = [
      row.year,
      row.projects.Affordable, row.projects.Mid, row.projects.Luxury, 
      { formula: `SUM(B${rowNum}:D${rowNum})` }, // Projects Total (E)
      row.units.Affordable, row.units.Mid, row.units.Luxury, 
      { formula: `SUM(F${rowNum}:H${rowNum})` }, // Units Total (I)
      row.bhk['1 BHK'], row.bhk['2 BHK'], row.bhk['3 BHK'], row.bhk['4 / (+) BHK'], 
      { formula: `SUM(J${rowNum}:M${rowNum})` }, // BHK Total (N)
      row.sold.Numbers, 
      { formula: `IF(I${rowNum}>0, O${rowNum}/I${rowNum}, 0)` } // Percentages (P)
    ];
    newRow.getCell(16).numFmt = '0%';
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
      // Only set alignment if not already set (to preserve Title and Header alignment)
      cell.alignment = cell.alignment || { horizontal: 'center', vertical: 'middle' };
    });
  });

  // Set column widths
  worksheet.columns.forEach(column => {
    column.width = 15;
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const filename = title ? `${title}.xlsx` : "summary_report.xlsx";
  saveAs(new Blob([buffer]), filename);
};
