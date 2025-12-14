
import React, { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import { generateStoryboard } from './services/geminiService';
import type { VideoSession } from './types';
import StoryboardTable from './components/StoryboardTable';
import Loader from './components/Loader';

const App: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [videoSessions, setVideoSessions] = useState<VideoSession[]>([]);
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    if (event.target.files && event.target.files[0]) {
      const selectedFile = event.target.files[0];
      if (selectedFile.type !== 'application/pdf') {
        setError("请上传 PDF 格式的文件");
        setFile(null);
        return;
      }
      setFile(selectedFile);
      setError(null);
    }
  };

  const fileToBase64 = (file: File): Promise<string> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = () => {
        const result = reader.result as string;
        // Remove the Data URL prefix (e.g., "data:application/pdf;base64,")
        const base64Data = result.split(',')[1];
        resolve(base64Data);
      };
      reader.onerror = (error) => reject(error);
    });
  };

  const handleSubmit = useCallback(async (event: React.FormEvent) => {
    event.preventDefault();
    if (!file || isLoading) return;

    setIsLoading(true);
    setError(null);
    setVideoSessions([]);

    try {
      const base64Data = await fileToBase64(file);
      const result = await generateStoryboard(base64Data, file.type);
      setVideoSessions(result);
    } catch (err: unknown) {
      if (err instanceof Error) {
        setError(err.message);
      } else {
        setError("发生未知错误");
      }
    } finally {
      setIsLoading(false);
    }
  }, [file, isLoading]);

  const handleDownloadExcel = () => {
    if (videoSessions.length === 0) return;

    // Create a new workbook
    const wb = XLSX.utils.book_new();

    videoSessions.forEach((session, index) => {
        const wsData = [
            ["课程脚本", "分镜脚本"], // Header
            ...session.scenes.map(scene => [scene.course_script, scene.storyboard_script])
        ];

        const ws = XLSX.utils.aoa_to_sheet(wsData);
        ws['!cols'] = [{ wch: 50 }, { wch: 50 }];

        // Excel sheet names strictly limited to 31 chars and cannot contain []*:?/
        let sheetName = session.video_title || `视频${index + 1}`;
        sheetName = sheetName.replace(/[\[\]\*:\?\/\\?]/g, '').substring(0, 30);
        
        // Ensure unique sheet names if titles are duplicates
        if (wb.SheetNames.includes(sheetName)) {
            sheetName = `${sheetName}_${index}`;
        }

        XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });

    XLSX.writeFile(wb, "AI_多视频分镜脚本.xlsx");
  };

  return (
    <div className="min-h-screen bg-gray-900 text-gray-200 font-sans">
      <main className="container mx-auto px-4 py-8 md:py-12">
        <header className="text-center mb-10">
          <h1 className="text-4xl md:text-5xl font-extrabold text-transparent bg-clip-text bg-gradient-to-r from-teal-300 to-blue-500">
            AI 通识课动画分镜生成器
          </h1>
          <p className="mt-4 text-lg text-gray-400 max-w-2xl mx-auto">
            上传课程设计 PDF，AI 自动识别表格中的“视频”环节，按视频拆分并生成分镜。
          </p>
        </header>

        <div className="max-w-4xl mx-auto">
          <form onSubmit={handleSubmit} className="space-y-6">
            
            <div 
              className={`relative border-2 border-dashed rounded-lg p-8 flex flex-col items-center justify-center transition-all duration-200 
                ${file ? 'border-teal-500 bg-teal-900/20' : 'border-gray-700 bg-gray-800 hover:bg-gray-750 hover:border-gray-500'}
                ${isLoading ? 'opacity-50 cursor-not-allowed' : 'cursor-pointer'}
              `}
              onClick={() => !isLoading && fileInputRef.current?.click()}
            >
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleFileChange}
                accept=".pdf"
                className="hidden"
                disabled={isLoading}
              />
              
              {file ? (
                <div className="flex flex-col items-center">
                   <svg xmlns="http://www.w3.org/2000/svg" className="h-12 w-12 text-teal-400 mb-2" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                      <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5} d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
                   </svg>
                   <span className="text-teal-300 font-medium text-lg">{file.name}</span>
                   <span className="text-teal-500/70 text-sm mt-1">点击更换文件</span>
                </div>
              ) : (
                <div className="flex flex-col items-center">
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-12 w-12 text-gray-400 mb-2" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5} d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
                  </svg>
                  <span className="text-gray-300 font-medium">点击上传 PDF 文档</span>
                  <span className="text-gray-500 text-sm mt-1">支持包含课程表格的 PDF 文件</span>
                </div>
              )}
            </div>

            <button
              type="submit"
              disabled={isLoading || !file}
              className="w-full flex justify-center items-center px-6 py-3 border border-transparent text-base font-medium rounded-md shadow-sm text-white bg-teal-600 hover:bg-teal-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-offset-gray-900 focus:ring-teal-500 disabled:bg-gray-600 disabled:text-gray-400 disabled:cursor-not-allowed transition-all duration-200"
            >
              {isLoading ? '正在识别视频环节并生成分镜...' : '开始生成分镜脚本'}
            </button>
          </form>

          <div className="mt-12">
            {isLoading && <Loader />}
            {error && (
              <div className="bg-red-900/50 border border-red-700 text-red-300 px-4 py-3 rounded-lg text-center" role="alert">
                <strong className="font-bold">错误!</strong>
                <span className="block sm:inline ml-2">{error}</span>
              </div>
            )}
            
            {videoSessions.length > 0 && !isLoading && (
              <div className="space-y-8 animate-fade-in">
                 <div className="flex items-center justify-between mb-4">
                    <h2 className="text-xl font-bold text-gray-100">
                        识别到 {videoSessions.length} 个视频环节
                    </h2>
                    <button 
                      onClick={handleDownloadExcel}
                      className="flex items-center space-x-2 px-4 py-2 bg-green-700 hover:bg-green-600 text-white rounded-md transition-colors shadow-lg"
                      title="下载为 .xlsx 格式，每个视频一个工作表"
                    >
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
                      </svg>
                      <span>下载 Excel 表格 (多Sheet)</span>
                    </button>
                 </div>
                 
                 {videoSessions.map((session, index) => (
                    <StoryboardTable 
                        key={index} 
                        title={session.video_title} 
                        scenes={session.scenes} 
                    />
                 ))}
              </div>
            )}

            {!isLoading && !error && videoSessions.length === 0 && (
                <div className="text-center py-12 px-6 bg-gray-800/30 rounded-lg border-2 border-dashed border-gray-700/50">
                    <h3 className="text-lg font-medium text-gray-400">准备就绪</h3>
                    <p className="mt-2 text-sm text-gray-500">上传 PDF 后，AI 将自动拆分不同的视频环节并生成分镜</p>
                </div>
            )}
          </div>
        </div>
      </main>
    </div>
  );
};

export default App;
