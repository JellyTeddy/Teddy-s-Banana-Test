
import React, { useState, useCallback } from 'react';
import { TestCaseType, TestCase } from './types';
import { generateTestCases } from './services/geminiService';
import { exportToExcel } from './utils/excelUtils';
import { ChecklistIcon, IntegrationTestIcon, UploadIcon, DocumentIcon, CloseIcon, TeddyBearIcon } from './components/Icons';

declare const JSZip: any;

const extractTextFromBinaryFile = async (file: File): Promise<string> => {
  try {
    const buffer = await file.arrayBuffer();
    const view = new DataView(buffer);
    const len = view.byteLength;
    let result = "";
    
    // HWP files typically use UTF-16LE for text storage in the binary stream.
    // We scan for valid printable characters to extract content.
    for (let i = 0; i < len - 1; i += 2) {
      const code = view.getUint16(i, true); // Little-endian
      
      if (
        (code >= 0xAC00 && code <= 0xD7A3) || // Hangul Syllables
        (code >= 0x0020 && code <= 0x007E) || // Basic ASCII (Alphanumeric + Punctuation)
        code === 0x000A || code === 0x000D || // Newlines
        (code >= 0x3131 && code <= 0x318E)    // Hangul Compatibility Jamo
      ) {
        result += String.fromCharCode(code);
      } else {
        // Add a space when skipping binary data to prevent merging words, but avoid multiple spaces
        if (result.length > 0 && result[result.length - 1] !== ' ') {
          result += ' ';
        }
      }
    }

    // Clean up whitespace
    return result.replace(/\s+/g, ' ').trim();
  } catch (e) {
    console.error("Binary extraction failed", e);
    return "";
  }
};

const extractTextFromFile = async (file: File): Promise<string> => {
  const extension = file.name.split('.').pop()?.toLowerCase();
  let zip;

  // Try to load the file as a ZIP archive (works for pptx, docx, hwpx)
  try {
    zip = await JSZip.loadAsync(file);
  } catch (e) {
    // If ZIP loading fails and it is an HWP file, try binary extraction
    if (extension === 'hwp') {
      console.warn("ZIP load failed for HWP, attempting binary extraction...");
      const binaryText = await extractTextFromBinaryFile(file);
      
      // If we extracted a reasonable amount of text, return it.
      // Otherwise, assume it's compressed or unreadable and throw the specific error.
      if (binaryText && binaryText.length > 50) {
        return binaryText;
      }

      throw new Error("업로드하신 HWP 파일은 구형(바이너리) 형식이며 텍스트를 추출할 수 없습니다. 한글 프로그램에서 '다른 이름으로 저장'을 선택하여 '한글 표준 문서 (*.hwpx)' 또는 '워드 문서 (*.docx)' 형식으로 저장 후 다시 시도해주세요.");
    }
    console.error("Zip load error:", e);
    throw new Error("파일 형식을 인식할 수 없거나 손상된 파일입니다.");
  }

  const parser = new DOMParser();
  let fullText = '';

  try {
    if (extension === 'pptx') {
      const slidePromises: Promise<string>[] = [];
      zip.folder('ppt/slides').forEach((relativePath: string, file: any) => {
        if (relativePath.startsWith('slide') && relativePath.endsWith('.xml')) {
          slidePromises.push(file.async('string'));
        }
      });

      const slideXmls = await Promise.all(slidePromises);
      for (const xmlString of slideXmls) {
        const xmlDoc = parser.parseFromString(xmlString, 'application/xml');
        const textNodes = xmlDoc.getElementsByTagName('a:t');
        for (let i = 0; i < textNodes.length; i++) {
          if (textNodes[i].textContent) {
            fullText += textNodes[i].textContent + '\n';
          }
        }
      }
    } else if (extension === 'docx') {
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        const xmlDoc = parser.parseFromString(docXml, 'application/xml');
        const textNodes = xmlDoc.getElementsByTagName('w:t');
        for (let i = 0; i < textNodes.length; i++) {
          if (textNodes[i].textContent) {
            fullText += textNodes[i].textContent + ' '; 
          }
        }
      }
    } else if (extension === 'hwp' || extension === 'hwpx') {
      // Handle HWPX (Open XML Format)
      // Text is usually located in Contents/sectionX.xml files
      const sections: { path: string, file: any }[] = [];
      
      zip.folder('Contents').forEach((relativePath: string, file: any) => {
        if (relativePath.match(/^section\d+\.xml$/)) {
            sections.push({ path: relativePath, file });
        }
      });

      if (sections.length === 0) {
          // If it opened as zip but has no sections, it might not be a valid HWPX structure
          // Try binary extraction as fallback even if zip succeeded (unlikely but safe)
          if (extension === 'hwp') {
             const binaryText = await extractTextFromBinaryFile(file);
             if (binaryText.length > 50) return binaryText;
          }
          throw new Error("HWP 파일 구조를 읽을 수 없습니다. .hwpx 형식으로 저장된 파일인지 확인해주세요.");
      }
      
      // Sort sections to ensure text order (section0.xml, section1.xml ...)
      sections.sort((a, b) => (a.path > b.path ? 1 : -1));

      for (const section of sections) {
          const xmlString = await section.file.async('string');
          const xmlDoc = parser.parseFromString(xmlString, 'application/xml');
          // HWPX text tags are usually <hp:t>
          const textNodes = xmlDoc.getElementsByTagName('hp:t');
          for (let i = 0; i < textNodes.length; i++) {
              if (textNodes[i].textContent) {
                  fullText += textNodes[i].textContent + ' ';
              }
          }
          fullText += '\n';
      }
    }
  } catch (e: any) {
    console.error("File parsing error", e);
    throw new Error(e.message || "파일 내용을 읽는 중 오류가 발생했습니다.");
  }

  if (!fullText.trim()) {
      // Last resort for HWP if XML parsing failed but it was a zip
      if (extension === 'hwp') {
        const binaryText = await extractTextFromBinaryFile(file);
        if (binaryText.length > 50) return binaryText;
      }
      throw new Error("파일에서 텍스트를 추출할 수 없습니다. 빈 파일이거나 텍스트가 이미지로 포함된 문서일 수 있습니다.");
  }

  return fullText.trim();
};


const App: React.FC = () => {
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [loadingText, setLoadingText] = useState<string>('');
  const [error, setError] = useState<string | null>(null);
  const [activeType, setActiveType] = useState<TestCaseType | null>(null);
  const [isDragging, setIsDragging] = useState<boolean>(false);

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      validateAndSetFile(file);
    }
  };
  
  const validateAndSetFile = (file: File) => {
    const validTypes = [
      'application/vnd.openxmlformats-officedocument.presentationml.presentation', // pptx
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document', // docx
      'application/x-hwp', // hwp
      'application/haansofthwp', // hwp alternate
      'application/vnd.hancom.hwp', // hwp alternate
      'application/vnd.hancom.hwpx', // hwpx
      'application/hwp+zip', // hwpx alternate
    ];
    // Some browsers might not strictly recognize hwp mime types, so we rely on extension too.
    const validExtensions = ['.pptx', '.docx', '.hwp', '.hwpx'];
    const fileExtension = '.' + file.name.split('.').pop()?.toLowerCase();

    if (validExtensions.includes(fileExtension)) {
      setSelectedFile(file);
      setError(null);
    } else {
      setError('유효하지 않은 파일 형식입니다. .pptx, .docx, .hwp, .hwpx 파일을 업로드해주세요.');
      setSelectedFile(null);
    }
  }

  const handleDragOver = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(true);
  };
  
  const handleDragLeave = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(false);
    const file = event.dataTransfer.files?.[0];
    if (file) {
      validateAndSetFile(file);
    }
  };

  const handleGenerate = useCallback(async (type: TestCaseType) => {
    if (!selectedFile || isLoading) return;

    setIsLoading(true);
    setError(null);
    setActiveType(type);

    try {
      setLoadingText('파일 분석 및 텍스트 추출 중...');
      const fileContent = await extractTextFromFile(selectedFile);

      if (!fileContent) {
          throw new Error('추출된 텍스트가 없습니다.');
      }
      
      setLoadingText('AI가 테스트 케이스를 작성 중입니다...');
      const testCases = await generateTestCases(fileContent, type);
      
      if (testCases && testCases.length > 0) {
        exportToExcel(testCases, `${type.toLowerCase()}_test_cases.xlsx`);
      } else {
        setError('생성된 테스트 케이스가 없습니다. 파일 내용을 확인해주세요.');
      }
    } catch (err: any) {
      console.error(err);
      setError(err.message || '작업 중 오류가 발생했습니다.');
    } finally {
      setIsLoading(false);
      setActiveType(null);
      setLoadingText('');
    }
  }, [selectedFile, isLoading]);

  return (
    <div className="min-h-screen bg-yellow-100 flex flex-col items-center justify-center p-4 font-sans text-gray-800">
      <div className="w-full max-w-4xl mx-auto">
        <header className="text-center mb-8">
          <div className="flex justify-center items-center gap-4 mb-2">
            <TeddyBearIcon className="w-16 h-16 text-yellow-800" />
          </div>
          <h1 className="text-4xl md:text-5xl font-bold text-yellow-900 tracking-tight">
            Teddy's Banana Test Cases
          </h1>
          <p className="mt-2 text-lg text-yellow-800">
            기획서 파일을 첨부하고 원하는 테스트 케이스를 생성하세요.
          </p>
        </header>

        <main className="bg-white/70 backdrop-blur-sm rounded-2xl shadow-lg p-6 md:p-8 space-y-6">
          <div className="w-full">
            <label className="block text-lg font-semibold mb-2 text-yellow-900">
              기획서 파일 첨부 (PPTX, DOCX, HWP/HWPX)
            </label>
            {selectedFile ? (
              <div className="p-4 border-2 border-green-500 bg-green-50 rounded-lg flex items-center justify-between transition-all duration-300">
                <div className="flex items-center gap-3 overflow-hidden">
                  <DocumentIcon className="w-6 h-6 text-green-700 flex-shrink-0" />
                  <div className="flex-grow overflow-hidden">
                     <p className="font-semibold text-green-900 truncate">{selectedFile.name}</p>
                     <p className="text-sm text-gray-500">{(selectedFile.size / 1024).toFixed(2)} KB</p>
                  </div>
                </div>
                <button 
                  onClick={() => setSelectedFile(null)} 
                  className="p-1 rounded-full hover:bg-red-100 text-red-500 hover:text-red-700 transition-colors"
                  aria-label="Remove file"
                >
                  <CloseIcon className="w-5 h-5" />
                </button>
              </div>
            ) : (
              <div
                onDrop={handleDrop}
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                className={`flex justify-center items-center w-full h-48 px-6 transition-colors duration-300 bg-white border-2 border-yellow-300 border-dashed rounded-lg appearance-none cursor-pointer hover:border-yellow-500 focus:outline-none ${isDragging ? 'border-yellow-500 bg-yellow-50' : ''}`}
              >
                <label htmlFor="file-upload" className="flex flex-col items-center space-y-2 text-center">
                  <UploadIcon className="w-10 h-10 text-yellow-500" />
                  <span className="font-medium text-gray-600">
                    PPTX, DOCX, HWP(HWPX) 파일을 드래그하거나{' '}
                    <span className="text-yellow-600 underline">클릭해서 업로드하세요</span>
                  </span>
                  <span className="text-xs text-gray-500">(.pptx, .docx, .hwp, .hwpx)</span>
                </label>
                <input
                  id="file-upload"
                  name="file-upload"
                  type="file"
                  className="sr-only"
                  accept=".pptx,.docx,.hwp,.hwpx,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/x-hwp,application/haansofthwp,application/vnd.hancom.*"
                  onChange={handleFileChange}
                />
              </div>
            )}
          </div>

          {error && <div className="bg-red-100 border-l-4 border-red-500 text-red-700 p-4 rounded-md" role="alert">
              <p className="font-bold">알림</p>
              <p>{error}</p>
            </div>
          }

          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <ActionButton
              type={TestCaseType.CHECKLIST}
              onClick={handleGenerate}
              isLoading={isLoading && activeType === TestCaseType.CHECKLIST}
              isDisabled={!selectedFile || isLoading}
              loadingText={loadingText}
            >
              <ChecklistIcon className="w-6 h-6 mr-2" />
              체크리스트 생성
            </ActionButton>
            <ActionButton
              type={TestCaseType.INTEGRATION}
              onClick={handleGenerate}
              isLoading={isLoading && activeType === TestCaseType.INTEGRATION}
              isDisabled={!selectedFile || isLoading}
              loadingText={loadingText}
            >
              <IntegrationTestIcon className="w-6 h-6 mr-2" />
              통합 테스트케이스 생성
            </ActionButton>
          </div>
        </main>

        <footer className="text-center mt-8 text-sm text-yellow-700">
          <p>&copy; {new Date().getFullYear()} Teddy's Banana Corp. All Rights Reserved.</p>
        </footer>
      </div>
    </div>
  );
};

interface ActionButtonProps {
  type: TestCaseType;
  onClick: (type: TestCaseType) => void;
  isLoading: boolean;
  isDisabled: boolean;
  loadingText: string;
  children: React.ReactNode;
}

const ActionButton: React.FC<ActionButtonProps> = ({ type, onClick, isLoading, isDisabled, loadingText, children }) => (
  <button
    onClick={() => onClick(type)}
    disabled={isDisabled}
    className="flex items-center justify-center w-full px-4 py-4 text-lg font-semibold text-white bg-yellow-500 rounded-lg shadow-md hover:bg-yellow-600 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-yellow-500 disabled:bg-gray-300 disabled:cursor-not-allowed transition-all duration-300 transform hover:scale-105 break-keep"
  >
    {isLoading ? (
      <>
        <svg className="animate-spin -ml-1 mr-3 h-5 w-5 text-white flex-shrink-0" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
          <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
          <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
        </svg>
        <span className="truncate">{loadingText || '생성 중...'}</span>
      </>
    ) : (
      children
    )}
  </button>
);


export default App;