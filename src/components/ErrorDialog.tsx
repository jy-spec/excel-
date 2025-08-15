import React from 'react';
import { AlertTriangle, X, FileX, Shield, HardDrive, RefreshCw } from 'lucide-react';

interface ErrorDialogProps {
  isOpen: boolean;
  onClose: () => void;
  error: string;
  fileName?: string;
}

const ErrorDialog: React.FC<ErrorDialogProps> = ({ isOpen, onClose, error, fileName }) => {
  if (!isOpen) return null;

  // 根据错误类型获取图标和建议
  const getErrorInfo = (errorMessage: string) => {
    if (errorMessage.includes('不支持的文件格式')) {
      return {
        icon: <FileX className="w-8 h-8 text-red-500" />,
        title: '文件格式不支持',
        suggestions: [
          '确保文件是有效的Excel格式（.xlsx, .xls, .xlsm, .xlsb）',
          '检查文件是否损坏或被加密',
          '尝试在Excel中重新保存文件'
        ]
      };
    } else if (errorMessage.includes('文件过大')) {
      return {
        icon: <HardDrive className="w-8 h-8 text-orange-500" />,
        title: '文件过大',
        suggestions: [
          '请上传小于50MB的Excel文件',
          '可以尝试删除不必要的数据或图片',
          '将大文件拆分为多个小文件'
        ]
      };
    } else if (errorMessage.includes('密码保护')) {
      return {
        icon: <Shield className="w-8 h-8 text-yellow-500" />,
        title: '文件受密码保护',
        suggestions: [
          '请先在Excel中解除密码保护',
          '保存为无密码的Excel文件后重新上传',
          '确保文件没有工作表保护'
        ]
      };
    } else if (errorMessage.includes('工作表') && errorMessage.includes('不存在')) {
      return {
        icon: <FileX className="w-8 h-8 text-red-500" />,
        title: '工作表数据异常',
        suggestions: [
          '检查Excel文件是否包含有效的工作表',
          '确保工作表名称没有特殊字符',
          '尝试重新创建工作表'
        ]
      };
    } else if (errorMessage.includes('无效') || errorMessage.includes('损坏')) {
      return {
        icon: <RefreshCw className="w-8 h-8 text-red-500" />,
        title: '文件损坏或无效',
        suggestions: [
          '尝试在Excel中重新保存文件',
          '检查文件是否完整下载',
          '确保文件没有被病毒软件修改',
          '尝试从备份中恢复文件'
        ]
      };
    } else {
      return {
        icon: <AlertTriangle className="w-8 h-8 text-red-500" />,
        title: '解析失败',
        suggestions: [
          '检查文件格式是否正确',
          '确保文件没有损坏',
          '尝试重新保存Excel文件',
          '联系技术支持获取帮助'
        ]
      };
    }
  };

  const errorInfo = getErrorInfo(error);

  return (
    <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50 p-4">
      <div className="bg-white rounded-lg shadow-xl max-w-md w-full max-h-[80vh] overflow-y-auto">
        {/* 头部 */}
        <div className="flex items-center justify-between p-6 border-b">
          <div className="flex items-center space-x-3">
            {errorInfo.icon}
            <h3 className="text-lg font-semibold text-gray-900">
              {errorInfo.title}
            </h3>
          </div>
          <button
            onClick={onClose}
            className="text-gray-400 hover:text-gray-600 transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* 内容 */}
        <div className="p-6">
          {/* 文件信息 */}
          {fileName && (
            <div className="mb-4 p-3 bg-gray-50 rounded-lg">
              <p className="text-sm text-gray-600">
                <span className="font-medium">文件名：</span>{fileName}
              </p>
            </div>
          )}

          {/* 错误信息 */}
          <div className="mb-4">
            <h4 className="text-sm font-medium text-gray-900 mb-2">错误详情：</h4>
            <p className="text-sm text-red-600 bg-red-50 p-3 rounded-lg">
              {error}
            </p>
          </div>

          {/* 解决建议 */}
          <div className="mb-6">
            <h4 className="text-sm font-medium text-gray-900 mb-3">解决建议：</h4>
            <ul className="space-y-2">
              {errorInfo.suggestions.map((suggestion, index) => (
                <li key={index} className="flex items-start space-x-2">
                  <span className="text-blue-500 mt-1">•</span>
                  <span className="text-sm text-gray-700">{suggestion}</span>
                </li>
              ))}
            </ul>
          </div>

          {/* 常见问题提示 */}
          <div className="bg-blue-50 p-4 rounded-lg">
            <h5 className="text-sm font-medium text-blue-900 mb-2">💡 小贴士</h5>
            <p className="text-sm text-blue-700">
              如果问题持续存在，请检查浏览器控制台（F12）获取更详细的错误信息，
              或尝试使用其他浏览器上传文件。
            </p>
          </div>
        </div>

        {/* 底部按钮 */}
        <div className="flex justify-end space-x-3 p-6 border-t bg-gray-50">
          <button
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium text-gray-700 bg-white border border-gray-300 rounded-md hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2 transition-colors"
          >
            关闭
          </button>
          <button
            onClick={() => {
              onClose();
              window.location.reload();
            }}
            className="px-4 py-2 text-sm font-medium text-white bg-blue-600 border border-transparent rounded-md hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2 transition-colors"
          >
            重新尝试
          </button>
        </div>
      </div>
    </div>
  );
};

export default ErrorDialog;