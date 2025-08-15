import React, { useState } from 'react';
import { Download, Package, FileText, CheckCircle, AlertCircle, Clock, Trash2 } from 'lucide-react';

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

interface DownloadManagerProps {
  results: SplitResult[];
  onDownloadSingle: (result: SplitResult) => void;
  onDownloadAll: () => void;
  onClear: () => void;
  isGeneratingZip?: boolean;
}

const DownloadManager: React.FC<DownloadManagerProps> = ({
  results,
  onDownloadSingle,
  onDownloadAll,
  onClear,
  isGeneratingZip = false
}) => {
  const [downloadedFiles, setDownloadedFiles] = useState<Set<string>>(new Set());

  const formatFileSize = (bytes: number): string => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  };

  const formatTimestamp = (timestamp: number): string => {
    return new Date(timestamp).toLocaleTimeString('zh-CN', {
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit'
    });
  };

  const handleDownloadSingle = (result: SplitResult) => {
    onDownloadSingle(result);
    setDownloadedFiles(prev => new Set(prev).add(result.id));
  };

  const getStatusIcon = (status: string) => {
    switch (status) {
      case 'success':
        return <CheckCircle className="h-4 w-4 text-green-500" />;
      case 'error':
        return <AlertCircle className="h-4 w-4 text-red-500" />;
      case 'processing':
        return <Clock className="h-4 w-4 text-yellow-500" />;
      default:
        return <FileText className="h-4 w-4 text-gray-500" />;
    }
  };

  const getStatusText = (status: string) => {
    switch (status) {
      case 'success':
        return '成功';
      case 'error':
        return '失败';
      case 'processing':
        return '处理中';
      default:
        return '未知';
    }
  };

  const successResults = results.filter(r => r.status === 'success');
  const errorResults = results.filter(r => r.status === 'error');
  const processingResults = results.filter(r => r.status === 'processing');
  const totalSize = successResults.reduce((sum, r) => sum + (r.fileSize || 0), 0);

  if (results.length === 0) {
    return (
      <div className="text-center py-8">
        <Package className="h-12 w-12 mx-auto text-gray-400 mb-4" />
        <p className="text-gray-500">暂无拆分结果</p>
        <p className="text-sm text-gray-400 mt-1">完成拆分后，文件将在此处显示</p>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* 统计信息 */}
      <div className="flex items-center justify-between">
        <h3 className="text-lg font-medium text-gray-900 flex items-center space-x-2">
          <Download className="h-5 w-5" />
          <span>下载管理</span>
        </h3>
        
        <div className="flex items-center space-x-4">
          <div className="text-sm text-gray-500">
            {successResults.length} 个文件 • {formatFileSize(totalSize)}
          </div>
          
          {results.length > 0 && (
            <button
              onClick={onClear}
              className="flex items-center space-x-1 text-sm text-red-600 hover:text-red-800 transition-colors"
              disabled={processingResults.length > 0}
            >
              <Trash2 className="h-4 w-4" />
              <span>清空</span>
            </button>
          )}
        </div>
      </div>

      {/* 批量下载按钮 */}
      {successResults.length > 1 && (
        <div className="flex justify-center">
          <button
            onClick={onDownloadAll}
            disabled={isGeneratingZip}
            className={`
              flex items-center space-x-2 px-6 py-3 rounded-lg font-medium transition-all duration-200
              ${isGeneratingZip
                ? 'bg-gray-300 text-gray-500 cursor-not-allowed'
                : 'bg-green-600 hover:bg-green-700 text-white shadow-md hover:shadow-lg'
              }
            `}
          >
            {isGeneratingZip ? (
              <>
                <div className="animate-spin rounded-full h-4 w-4 border-b-2 border-white"></div>
                <span>正在打包...</span>
              </>
            ) : (
              <>
                <Package className="h-4 w-4" />
                <span>批量下载 ({successResults.length} 个文件)</span>
              </>
            )}
          </button>
        </div>
      )}

      {/* 状态统计 */}
      {(errorResults.length > 0 || processingResults.length > 0) && (
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {successResults.length > 0 && (
            <div className="bg-green-50 border border-green-200 rounded-lg p-3">
              <div className="flex items-center space-x-2">
                <CheckCircle className="h-4 w-4 text-green-500" />
                <span className="text-sm font-medium text-green-900">
                  成功 {successResults.length} 个
                </span>
              </div>
            </div>
          )}
          
          {processingResults.length > 0 && (
            <div className="bg-yellow-50 border border-yellow-200 rounded-lg p-3">
              <div className="flex items-center space-x-2">
                <Clock className="h-4 w-4 text-yellow-500" />
                <span className="text-sm font-medium text-yellow-900">
                  处理中 {processingResults.length} 个
                </span>
              </div>
            </div>
          )}
          
          {errorResults.length > 0 && (
            <div className="bg-red-50 border border-red-200 rounded-lg p-3">
              <div className="flex items-center space-x-2">
                <AlertCircle className="h-4 w-4 text-red-500" />
                <span className="text-sm font-medium text-red-900">
                  失败 {errorResults.length} 个
                </span>
              </div>
            </div>
          )}
        </div>
      )}

      {/* 文件列表 */}
      <div className="space-y-2">
        {results.map((result) => {
          const isDownloaded = downloadedFiles.has(result.id);
          
          return (
            <div
              key={result.id}
              className={`
                flex items-center justify-between p-4 border rounded-lg transition-all duration-200
                ${result.status === 'success' 
                  ? 'border-green-200 bg-green-50' 
                  : result.status === 'error'
                  ? 'border-red-200 bg-red-50'
                  : 'border-yellow-200 bg-yellow-50'
                }
              `}
            >
              <div className="flex items-center space-x-3 flex-1">
                {getStatusIcon(result.status)}
                
                <div className="flex-1 min-w-0">
                  <div className="flex items-center space-x-2">
                    <span className="font-medium text-gray-900 truncate">
                      {result.fileName}
                    </span>
                    {isDownloaded && (
                      <span className="text-xs bg-blue-100 text-blue-800 px-2 py-1 rounded">
                        已下载
                      </span>
                    )}
                  </div>
                  
                  <div className="flex items-center space-x-4 mt-1 text-sm text-gray-500">
                    <span>工作表: {result.sheetName}</span>
                    <span>状态: {getStatusText(result.status)}</span>
                    {result.fileSize && (
                      <span>大小: {formatFileSize(result.fileSize)}</span>
                    )}
                    <span>时间: {formatTimestamp(result.timestamp)}</span>
                  </div>
                  
                  {result.error && (
                    <div className="mt-2 text-sm text-red-600">
                      错误: {result.error}
                    </div>
                  )}
                </div>
              </div>

              <div className="flex items-center space-x-2">
                {result.status === 'success' && result.blob && (
                  <button
                    onClick={() => handleDownloadSingle(result)}
                    className="flex items-center space-x-1 px-3 py-2 bg-blue-600 hover:bg-blue-700 text-white text-sm rounded-md transition-colors"
                  >
                    <Download className="h-4 w-4" />
                    <span>下载</span>
                  </button>
                )}
                
                {result.status === 'processing' && (
                  <div className="animate-spin rounded-full h-4 w-4 border-b-2 border-yellow-500"></div>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {/* 下载提示 */}
      <div className="mt-6 p-4 bg-blue-50 border border-blue-200 rounded-lg">
        <div className="flex items-start space-x-2">
          <div className="text-blue-600 mt-0.5">💡</div>
          <div className="text-sm text-blue-800">
            <p className="font-medium mb-1">下载说明：</p>
            <ul className="space-y-1 text-xs">
              <li>• 单个下载：点击"下载"按钮直接下载文件</li>
              <li>• 批量下载：将所有成功的文件打包成ZIP文件下载</li>
              <li>• 文件格式：保持与原Excel文件相同的格式和样式</li>
              <li>• 本地处理：所有操作在浏览器本地完成，不会上传到服务器</li>
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
};

export default DownloadManager;