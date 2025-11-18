
import React, { useState, useCallback } from 'react';
import { TestCaseType, TestCase } from './types';
import { generateTestCases } from './services/geminiService';
import { exportToExcel } from './utils/excelUtils';
import { ChecklistIcon, IntegrationTestIcon, UnitTestIcon, BananaIcon, UploadIcon, DocumentIcon, CloseIcon } from './components/Icons';

declare const JSZip: any;

const extractTextFromPptx = async (file: File): Promise<string> => {
  const zip = await JSZip.loadAsync(file);
  const slidePromises: Promise<string>[] = [];
  
  zip.folder('ppt/slides').forEach((relativePath: string, file: any) => {
    if (relativePath.startsWith('slide') && relativePath.endsWith('.xml')) {
      slidePromises.push(file.async('string'));
    }
  });

  const slideXmls = await Promise.all(slidePromises);
  const parser = new DOMParser();
  let fullText = '';

  for (const xmlString of slideXmls) {
    const xmlDoc = parser.parseFromString(xmlString, 'application/xml');
    const textNodes = xmlDoc.getElementsByTagName('a:t');
    for (let i = 0; i < textNodes.length; i++) {
      if (textNodes[i].textContent) {
        fullText += textNodes[i].textContent + '\n';
      }
    }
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
      'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    ];
    const validExtension = '.pptx';
    const fileExtension = '.' + file.name.split('.').pop()?.toLowerCase();

    if (validTypes.includes(file.type) || fileExtension === validExtension) {
      setSelectedFile(file);
      setError(null);
    } else {
      setError('유효하지 않은 파일 형식입니다. .pptx 파일을 업로드해주세요.');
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
      setLoadingText('파일 분석 중...');
      const fileContent = await extractTextFromPptx(selectedFile);

      if (!fileContent) {
          setError('파일에서 텍스트를 추출할 수 없습니다. 파일이 비어있거나 손상되었을 수 있습니다.');
          setIsLoading(false);
          setActiveType(null);
          return;
      }
      
      setLoadingText('테스트 케이스 생성 중...');
      const testCases = await generateTestCases(fileContent, type);
      
      if (testCases && testCases.length > 0) {
        exportToExcel(testCases, `${type.toLowerCase()}_test_cases.xlsx`);
      } else {
        setError('생성된 테스트 케이스가 없습니다. 파일 내용을 확인해주세요.');
      }
    } catch (err) {
      console.error(err);
      setError('테스트 케이스 생성 중 오류가 발생했습니다. 잠시 후 다시 시도해주세요.');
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
          <div className="flex justify-center items-center gap-4">
            <BananaIcon className="w-12 h-12 text-yellow-500" />
            <h1 className="text-4xl md:text-5xl font-bold text-yellow-900 tracking-tight">
              Teddy's Banana Test Cases
            </h1>
          </div>
          <p className="mt-2 text-lg text-yellow-800">
            기획서 파일을 첨부하고 원하는 테스트 케이스를 생성하세요.
          </p>
        </header>

        <main className="bg-white/70 backdrop-blur-sm rounded-2xl shadow-lg p-6 md:p-8 space-y-6">
          <div className="w-full">
            <label className="block text-lg font-semibold mb-2 text-yellow-900">
              기획서 (PPTX) 파일 첨부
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
                    PPTX 파일을 여기에 드래그하거나{' '}
                    <span className="text-yellow-600 underline">클릭해서 업로드하세요</span>
                  </span>
                  <span className="text-xs text-gray-500">(.pptx)</span>
                </label>
                <input
                  id="file-upload"
                  name="file-upload"
                  type="file"
                  className="sr-only"
                  accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
                  onChange={handleFileChange}
                />
              </div>
            )}
          </div>

          {error && <div className="bg-red-100 border-l-4 border-red-500 text-red-700 p-4 rounded-md" role="alert">
              <p className="font-bold">오류 발생</p>
              <p>{error}</p>
            </div>
          }

          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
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
              type={TestCaseType.UNIT}
              onClick={handleGenerate}
              isLoading={isLoading && activeType === TestCaseType.UNIT}
              isDisabled={!selectedFile || isLoading}
              loadingText={loadingText}
            >
              <UnitTestIcon className="w-6 h-6 mr-2" />
              단위 테스트케이스 생성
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
    className="flex items-center justify-center w-full px-6 py-4 text-lg font-semibold text-white bg-yellow-500 rounded-lg shadow-md hover:bg-yellow-600 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-yellow-500 disabled:bg-gray-300 disabled:cursor-not-allowed transition-all duration-300 transform hover:scale-105"
  >
    {isLoading ? (
      <>
        <svg className="animate-spin -ml-1 mr-3 h-5 w-5 text-white" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
          <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
          <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
        </svg>
        {loadingText || '생성 중...'}
      </>
    ) : (
      children
    )}
  </button>
);


export default App;