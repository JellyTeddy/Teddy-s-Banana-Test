
import { GoogleGenAI, Type } from "@google/genai";
import { TestCaseType, TestCase } from '../types';

const getSystemInstruction = (type: TestCaseType): string => {
  const commonInstruction = `You are an expert QA engineer specializing in creating detailed test documentation from software planning documents. Your task is to generate test cases based on the provided text content from a presentation. The output must be a valid JSON array of objects. Each object must conform to the provided schema.`;

  switch (type) {
    case TestCaseType.CHECKLIST:
      return `${commonInstruction} Generate a high-level checklist. The 'testProcedure' and 'expectedResult' should be simple and easy to verify, often as a single step or a question. Focus on feature presence and basic functionality.`;
    case TestCaseType.UNIT:
      return `${commonInstruction} Generate detailed unit test cases. Focus on testing individual components, functions, or methods in isolation. 'testProcedure' should describe specific function calls with parameters, and 'expectedResult' should describe the return value or state change.`;
    case TestCaseType.INTEGRATION:
      return `${commonInstruction} Generate detailed integration test cases. Focus on the interaction and data flow between different modules, components, or services. 'testProcedure' should describe a sequence of actions that spans multiple components, and 'expectedResult' should describe the final outcome of the entire sequence.`;
  }
};

const getPrompt = (fileContent: string, type: TestCaseType) => {
  return `
      Here is the content extracted from a presentation file:
      ---
      ${fileContent}
      ---
      Based on the content above, generate a list of ${type.toLowerCase()} test cases in Korean.
      The output must be a valid JSON array of objects conforming to the schema.
      - "tcContent" (TC 내용): A brief, clear description of the test case.
      - "majorCategory" (대분류): The main feature or module.
      - "mediumCategory" (중분류): A sub-feature or component within the major category.
      - "minorCategory" (소분류): A specific function or user story.
      - "testProcedure" (테스트 절차): A step-by-step guide to execute the test.
      - "expectedResult" (결과): The expected outcome of the test procedure.
      - "remarks" (비고): Any additional notes or preconditions.
    `;
};

const responseSchema = {
  type: Type.ARRAY,
  items: {
    type: Type.OBJECT,
    properties: {
      tcContent: { type: Type.STRING, description: '테스트 케이스 내용' },
      majorCategory: { type: Type.STRING, description: '대분류' },
      mediumCategory: { type: Type.STRING, description: '중분류' },
      minorCategory: { type: Type.STRING, description: '소분류' },
      testProcedure: { type: Type.STRING, description: '테스트 절차' },
      expectedResult: { type: Type.STRING, description: '예상 결과' },
      remarks: { type: Type.STRING, description: '비고' },
    },
    required: ["tcContent", "majorCategory", "mediumCategory", "minorCategory", "testProcedure", "expectedResult", "remarks"]
  }
};

export const generateTestCases = async (fileContent: string, type: TestCaseType): Promise<TestCase[]> => {
  if (!process.env.API_KEY) {
    throw new Error("API_KEY environment variable not set");
  }

  const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

  const prompt = getPrompt(fileContent, type);

  const response = await ai.models.generateContent({
    model: "gemini-2.5-pro",
    contents: prompt,
    config: {
      systemInstruction: getSystemInstruction(type),
      responseMimeType: "application/json",
      responseSchema: responseSchema,
      temperature: 0.5,
    },
  });

  try {
    const jsonString = response.text.trim();
    const parsedJson = JSON.parse(jsonString);
    // Basic validation to ensure it's an array of objects
    if (Array.isArray(parsedJson) && (parsedJson.length === 0 || typeof parsedJson[0] === 'object')) {
      return parsedJson as TestCase[];
    }
    throw new Error('API returned data in an unexpected format.');
  } catch (error) {
    console.error("Failed to parse Gemini response:", error);
    console.error("Raw response text:", response.text);
    throw new Error('Failed to parse test cases from the API response.');
  }
};