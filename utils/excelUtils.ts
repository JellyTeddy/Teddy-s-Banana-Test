
import { TestCase } from '../types';

// We assume XLSX is loaded globally from xlsx-js-style
declare const XLSX: any;

export const exportToExcel = (data: TestCase[], fileName: string): void => {
  const worksheetData = data.map(tc => ({
    'TC 내용': tc.tcContent,
    '대분류': tc.majorCategory,
    '중분류': tc.mediumCategory,
    '소분류': tc.minorCategory,
    '테스트 절차': tc.testProcedure,
    '결과': tc.expectedResult,
    '비고': tc.remarks,
  }));

  const worksheet = XLSX.utils.json_to_sheet(worksheetData);

  // Define styles: Wrap Text + Vertical Top alignment
  const cellStyle = {
    alignment: {
      wrapText: true,
      vertical: 'top'
    }
  };

  // Apply style to all data cells
  const range = XLSX.utils.decode_range(worksheet['!ref']);
  for (let R = range.s.r; R <= range.e.r; ++R) {
    for (let C = range.s.c; C <= range.e.c; ++C) {
      const cell_address = XLSX.utils.encode_cell({ r: R, c: C });
      if (!worksheet[cell_address]) continue;
      
      // Apply style if it's not the header row (optional, but good practice)
      // Actually applying to header is fine too, but usually bold header is preferred.
      if (R === 0) {
         worksheet[cell_address].s = {
            font: { bold: true },
            alignment: { horizontal: 'center', vertical: 'center' },
            fill: { fgColor: { rgb: "FFF0E0" } } // Light orange header
         };
      } else {
         worksheet[cell_address].s = cellStyle;
      }
    }
  }

  // Auto-fit columns (width estimate)
  const colWidths = Object.keys(worksheetData[0] || {}).map(key => {
    // const maxLength = Math.max(
    //   ...worksheetData.map(row => String(row[key as keyof typeof row] || '').length),
    //   key.length
    // );
    // For wrap text, we don't want massive widths, just reasonable ones
    return { wch: 40 }; 
  });
  worksheet['!cols'] = colWidths;

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'TestCases');

  XLSX.writeFile(workbook, fileName);
};
