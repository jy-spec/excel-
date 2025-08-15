import React, { useState, useCallback } from 'react';
import { FileSpreadsheet, HelpCircle, Github } from 'lucide-react';
import FileUpload from './components/FileUpload';
import SheetPreview from './components/SheetPreview';
import SplitSettings, { SplitOptions } from './components/SplitSettings';
import DownloadManager from './components/DownloadManager';
import HelpPage from './components/HelpPage';
import ErrorDialog from './components/ErrorDialog';
import { 
  parseExcelFile, 
  WorksheetInfo, 
  splitWorksheets, 
  downloadFile, 
  downloadAllFiles
} from './lib/excel-processor-exceljs';

interface SplitResult {
  id: string;
  fileName: string;
  sheetName: string;
  fileSize: number;
  status: 'success' | 'error' | 'processing';
  blob?: Blob;
  error?: string;
  timestamp: number;
}

type AppStep = 'upload' | 'preview' | 'settings' | 'download';

function App() {
  const [currentStep, setCurrentStep] = useState<AppStep>('upload');
  const [uploadedFile, setUploadedFile] = useState<File | null>(null);
  const [worksheets, setWorksheets] = useState<WorksheetInfo[]>([]);
  const [selectedSheets, setSelectedSheets] = useState<string[]>([]);
  const [splitResults, setSplitResults] = useState<SplitResult[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isGeneratingZip, setIsGeneratingZip] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [errorDialog, setErrorDialog] = useState<{
    isOpen: boolean;
    error: string;
    fileName?: string;
  }>({ isOpen: false, error: '', fileName: undefined });
  const [processingProgress, setProcessingProgress] = useState(0);

  const handleFileSelect = useCallback(async (file: File) => {
    setIsProcessing(true);
    setUploadedFile(file);
    
    try {
      const parsedWorksheets = await parseExcelFile(file);
      setWorksheets(parsedWorksheets);
      setSelectedSheets(parsedWorksheets.map(w => w.name));
      setCurrentStep('preview');
    } catch (error) {
      // 详细的错误日志输出
      console.group('📋 Excel文件解析错误详情');
      console.error('❌ 错误对象:', error);
      console.log('📁 文件信息:', {
        name: file.name,
        size: file.size,
        type: file.type,
        lastModified: new Date(file.lastModified).toLocaleString()
      });
      
      if (error instanceof Error) {
        console.error('📝 错误消息:', error.message);
        console.error('🔍 错误堆栈:', error.stack);
      }
      
      // 检查文件基本信息
      const fileExtension = file.name.toLowerCase().split('.').pop();
      console.log('🔧 文件扩展名:', fileExtension);
      console.log('📊 文件大小 (MB):', (file.size / 1024 / 1024).toFixed(2));
      
      console.groupEnd();
      
      // 提取具体的错误信息
      let errorMessage = '解析Excel文件失败';
      let errorDetails = '';
      
      if (error instanceof Error) {
        errorMessage = error.message;
        
        // 根据错误类型提供具体的解决建议
        if (errorMessage.includes('不支持的文件格式')) {
          errorDetails = '\n\n解决方案：\n• 请确保文件是有效的Excel格式（.xlsx, .xls, .xlsm, .xlsb）\n• 检查文件是否损坏或被加密';
        } else if (errorMessage.includes('文件过大')) {
          errorDetails = '\n\n解决方案：\n• 请上传小于50MB的Excel文件\n• 可以尝试删除不必要的数据或图片';
        } else if (errorMessage.includes('密码保护')) {
          errorDetails = '\n\n解决方案：\n• 请先在Excel中解除密码保护\n• 保存为无密码的Excel文件后重新上传';
        } else if (errorMessage.includes('工作表') && errorMessage.includes('不存在')) {
          errorDetails = '\n\n解决方案：\n• 检查Excel文件是否包含有效的工作表\n• 确保工作表名称没有特殊字符';
        } else if (errorMessage.includes('无效') || errorMessage.includes('损坏')) {
          errorDetails = '\n\n解决方案：\n• 尝试在Excel中重新保存文件\n• 检查文件是否完整下载\n• 确保文件没有被病毒软件修改';
        } else {
          errorDetails = '\n\n建议：\n• 检查文件格式是否正确\n• 确保文件没有损坏\n• 尝试重新保存Excel文件';
        }
      }
      
      // 显示详细的错误信息
       setErrorDialog({
         isOpen: true,
         error: errorMessage,
         fileName: file.name
       });
    } finally {
      setIsProcessing(false);
    }
  }, []);

  const handleSheetToggle = useCallback((sheetName: string) => {
    setSelectedSheets(prev => 
      prev.includes(sheetName)
        ? prev.filter(name => name !== sheetName)
        : [...prev, sheetName]
    );
  }, []);

  const handleSelectAll = useCallback(() => {
    setSelectedSheets(worksheets.map(w => w.name));
  }, [worksheets]);

  const handleDeselectAll = useCallback(() => {
    setSelectedSheets([]);
  }, []);

  const handleSplit = useCallback(async (settings: SplitOptions) => {
    if (!uploadedFile) return;
    
    setIsProcessing(true);
    setCurrentStep('download');
    setSplitResults([]);
    setProcessingProgress(0);
    
    // 创建初始结果状态
    const initialResults: SplitResult[] = settings.selectedSheets.map(sheetName => ({
      id: `${sheetName}-${Date.now()}`,
      fileName: settings.fileNamePattern
        .replace('{sheetName}', sheetName)
        .replace('{originalName}', uploadedFile.name.replace(/\.[^/.]+$/, ''))
        .replace('{date}', new Date().toISOString().split('T')[0])
        + '.' + settings.outputFormat,
      sheetName,
      fileSize: 0,
      status: 'processing' as const,
      timestamp: Date.now()
    }));
    
    setSplitResults(initialResults);
    
    try {
      const results = await splitWorksheets(
        uploadedFile,
        settings,
        (progress, message) => {
          setProcessingProgress(progress);
        }
      );
      
      // 更新结果状态
      const updatedResults: SplitResult[] = results.map((result, index) => {
        const initialResult = initialResults[index];
        
        return {
          ...initialResult,
          status: 'success' as const,
          blob: result.blob,
          fileSize: result.size
        };
      });
      
      setSplitResults(updatedResults);
      
      console.log('✅ ExcelJS拆分完成:', {
        totalFiles: updatedResults.length,
        successFiles: updatedResults.filter(r => r.status === 'success').length
      });
      
    } catch (error) {
      console.error('拆分过程中发生错误:', error);
      
      // 将所有结果标记为错误
      const errorResults: SplitResult[] = initialResults.map(result => ({
        ...result,
        status: 'error' as const,
        error: error instanceof Error ? error.message : '拆分失败'
      }));
      
      setSplitResults(errorResults);
    } finally {
      setIsProcessing(false);
      setProcessingProgress(100);
    }
  }, [uploadedFile]);

  const handleDownloadSingle = useCallback((result: SplitResult) => {
    if (result.blob) {
      const generatedFile = {
        id: result.id,
        name: result.fileName,
        blob: result.blob,
        size: result.fileSize
      };
      downloadFile(generatedFile);
    }
  }, []);

  const handleDownloadAll = useCallback(async () => {
    const successResults = splitResults.filter(r => r.status === 'success' && r.blob);
    if (successResults.length === 0) return;
    
    setIsGeneratingZip(true);
    
    try {
      const files = successResults.map(result => ({
        id: result.id,
        name: result.fileName,
        blob: result.blob!,
        size: result.fileSize
      }));
      
      const originalName = uploadedFile?.name.replace(/\.[^/.]+$/, '') || 'excel-split';
      const zipFileName = `${originalName}-拆分结果.zip`;
      
      await downloadAllFiles(files, zipFileName);
    } catch (error) {
      console.error('批量下载失败:', error);
      alert('批量下载失败，请尝试单个下载。');
    } finally {
      setIsGeneratingZip(false);
    }
  }, [splitResults, uploadedFile]);

  const handleClearResults = useCallback(() => {
    setSplitResults([]);
    setCurrentStep('upload');
    setUploadedFile(null);
    setWorksheets([]);
    setSelectedSheets([]);
    setProcessingProgress(0);
  }, []);

  const renderStepIndicator = () => {
    const steps = [
      { key: 'upload', label: '上传文件', completed: currentStep !== 'upload' },
      { key: 'preview', label: '预览工作表', completed: ['settings', 'download'].includes(currentStep) },
      { key: 'settings', label: '拆分设置', completed: currentStep === 'download' },
      { key: 'download', label: '下载文件', completed: false }
    ];

    return (
      <div className="flex items-center justify-center space-x-4 mb-8">
        {steps.map((step, index) => (
          <React.Fragment key={step.key}>
            <div className="flex items-center space-x-2">
              <div className={`
                w-8 h-8 rounded-full flex items-center justify-center text-sm font-medium
                ${step.completed 
                  ? 'bg-green-500 text-white' 
                  : currentStep === step.key
                  ? 'bg-blue-500 text-white'
                  : 'bg-gray-200 text-gray-600'
                }
              `}>
                {step.completed ? '✓' : index + 1}
              </div>
              <span className={`text-sm font-medium ${
                currentStep === step.key ? 'text-blue-600' : 'text-gray-600'
              }`}>
                {step.label}
              </span>
            </div>
            {index < steps.length - 1 && (
              <div className={`w-8 h-0.5 ${
                step.completed ? 'bg-green-500' : 'bg-gray-200'
              }`} />
            )}
          </React.Fragment>
        ))}
      </div>
    );
  };

  const renderCurrentStep = () => {
    switch (currentStep) {
      case 'upload':
        return (
          <FileUpload
            onFileSelect={handleFileSelect}
            acceptedTypes={['.xlsx', '.xls']}
            maxSize={50 * 1024 * 1024} // 50MB
            isLoading={isProcessing}
          />
        );
      
      case 'preview':
        return (
          <div className="space-y-6">
            <SheetPreview
              worksheets={worksheets}
              selectedSheets={selectedSheets}
              onSheetToggle={handleSheetToggle}
              onSelectAll={handleSelectAll}
              onDeselectAll={handleDeselectAll}
            />
            
            <div className="flex justify-between">
              <button
                onClick={() => setCurrentStep('upload')}
                className="px-4 py-2 text-gray-600 hover:text-gray-800 transition-colors"
              >
                ← 重新上传
              </button>
              
              <button
                onClick={() => setCurrentStep('settings')}
                disabled={selectedSheets.length === 0}
                className={`
                  px-6 py-2 rounded-lg font-medium transition-colors
                  ${selectedSheets.length > 0
                    ? 'bg-blue-600 hover:bg-blue-700 text-white'
                    : 'bg-gray-300 text-gray-500 cursor-not-allowed'
                  }
                `}
              >
                下一步：设置拆分 →
              </button>
            </div>
          </div>
        );
      
      case 'settings':
        return (
          <div className="space-y-6">
            <SplitSettings
              worksheets={worksheets}
              selectedSheets={selectedSheets}
              onSheetToggle={handleSheetToggle}
              onSelectAll={handleSelectAll}
              onDeselectAll={handleDeselectAll}
              onSplit={handleSplit}
              isProcessing={isProcessing}
            />
            
            <div className="flex justify-between">
              <button
                onClick={() => setCurrentStep('preview')}
                className="px-4 py-2 text-gray-600 hover:text-gray-800 transition-colors"
                disabled={isProcessing}
              >
                ← 返回预览
              </button>
            </div>
          </div>
        );
      
      case 'download':
        return (
          <div className="space-y-6">
            {isProcessing && (
              <div className="text-center py-8">
                <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-blue-500 mx-auto mb-4"></div>
                <p className="text-gray-600 mb-2">正在拆分Excel文件...</p>
                <div className="w-full max-w-md mx-auto bg-gray-200 rounded-full h-2">
                  <div 
                    className="bg-blue-600 h-2 rounded-full transition-all duration-300"
                    style={{ width: `${processingProgress}%` }}
                  ></div>
                </div>
                <p className="text-sm text-gray-500 mt-2">{processingProgress}%</p>
              </div>
            )}
            
            <DownloadManager
              results={splitResults}
              onDownloadSingle={handleDownloadSingle}
              onDownloadAll={handleDownloadAll}
              onClear={handleClearResults}
              isGeneratingZip={isGeneratingZip}
            />
          </div>
        );
      
      default:
        return null;
    }
  };

  return (
    <div className="min-h-screen bg-gray-50">
      {/* 头部 */}
      <header className="bg-white shadow-sm border-b">
        <div className="max-w-6xl mx-auto px-4 py-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center space-x-3">
              <FileSpreadsheet className="h-8 w-8 text-blue-600" />
              <div>
                <h1 className="text-2xl font-bold text-gray-900">Excel拆分工具</h1>
                <p className="text-sm text-gray-500">将多工作表Excel文件拆分为独立文件，完全保持原有格式</p>
              </div>
            </div>
            
            <div className="flex items-center space-x-4">
              <button
                onClick={() => setShowHelp(true)}
                className="flex items-center space-x-1 text-gray-600 hover:text-gray-800 transition-colors"
              >
                <HelpCircle className="h-5 w-5" />
                <span>帮助</span>
              </button>
              
              <a
                href="https://github.com"
                target="_blank"
                rel="noopener noreferrer"
                className="flex items-center space-x-1 text-gray-600 hover:text-gray-800 transition-colors"
              >
                <Github className="h-5 w-5" />
                <span>GitHub</span>
              </a>
            </div>
          </div>
        </div>
      </header>



      {/* 主内容 */}
      <main className="max-w-6xl mx-auto px-4 py-8">
        {renderStepIndicator()}
        {renderCurrentStep()}
      </main>

      {/* 页脚 */}
      <footer className="bg-white border-t mt-16">
        <div className="max-w-6xl mx-auto px-4 py-6">
          <div className="text-center text-sm text-gray-500">
            <p>Excel拆分工具 - 完全保持原有格式的工作表拆分解决方案</p>
            <p className="mt-1">本工具在浏览器本地运行，不会上传您的文件到服务器</p>
            <p className="mt-1">【制作人：李海欣】</p>
          </div>
        </div>
      </footer>
      
      {/* 帮助页面 */}
      {showHelp && (
        <HelpPage onClose={() => setShowHelp(false)} />
      )}
      
      {/* 错误对话框 */}
      <ErrorDialog
        isOpen={errorDialog.isOpen}
        error={errorDialog.error}
        fileName={errorDialog.fileName}
        onClose={() => setErrorDialog({ isOpen: false, error: '', fileName: undefined })}
      />
    </div>
  );
}

export default App;