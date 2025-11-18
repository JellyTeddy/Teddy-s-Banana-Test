
export enum TestCaseType {
  CHECKLIST = 'CHECKLIST',
  UNIT = 'UNIT',
  INTEGRATION = 'INTEGRATION',
}

export interface TestCase {
  tcContent: string;
  majorCategory: string;
  mediumCategory: string;
  minorCategory: string;
  testProcedure: string;
  expectedResult: string;
  remarks: string;
}
