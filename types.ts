
export enum TestCaseType {
  CHECKLIST = 'CHECKLIST',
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