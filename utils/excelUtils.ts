
import { TestCase } from '../types';

// This function assumes the xlsx library is loaded from a CDN.
// We declare 'XLSX' to inform TypeScript about the global variable.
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
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'TestCases');

  // Auto-fit columns
  const colWidths = Object.keys(worksheetData[0] || {}).map(key => {
    const maxLength = Math.max(
      ...worksheetData.map(row => String(row[key as keyof typeof row] || '').length),
      key.length
    );
    return { wch: maxLength + 2 }; // +2 for padding
  });
  worksheet['!cols'] = colWidths;

  XLSX.writeFile(workbook, fileName);
};
