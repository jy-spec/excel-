import React, { useState } from 'react';
import { Settings, Download, FileText, AlertTriangle, CheckCircle } from 'lucide-react';
import { WorksheetInfo } from '../lib/excel-processor';

interface SplitSettingsProps {
  worksheets: WorksheetInfo[];
  selectedSheets: string[];
  onSheetToggle: (sheetName: string) => void;
  onSelectAll: () => void;
  onDeselectAll: () => void;
  onSplit: (settings: SplitOptions) => void;
  isProcessing?: boolean;
}

export interface SplitOptions {
  selectedSheets: string[];
  fileNamePattern: string;
  includeEmptySheets: boolean;
  preserveFormulas: boolean;
  preserveComments: boolean;
  outputFormat: 'xlsx' | 'xls';
}

const SplitSettings: React.FC<SplitSettingsProps> = ({
  worksheets,
  selectedSheets,
  onSheetToggle,
  onSelectAll,
  onDeselectAll,
  onSplit,
  isProcessing = false
}) => {
  const [fileNamePattern, setFileNamePattern] = useState('{sheetName}');
  const [includeEmptySheets, setIncludeEmptySheets] = useState(false);
  const [preserveFormulas, setPreserveFormulas] = useState(true);
  const [preserveComments, setPreserveComments] = useState(true);
  const [outputFormat, setOutputFormat] = useState<'xlsx' | 'xls'>('xlsx');
  const [showAdvanced, setShowAdvanced] = useState(false);

  const getPreviewFileName = (sheetName: string): string => {
    return fileNamePattern
      .replace('{sheetName}', sheetName)
      .replace('{originalName}', '原文件名')
      .replace('{date}', new Date().toISOString().split('T')[0])
      + '.' + outputFormat;
  };

  const validateSettings = (): { isValid: boolean; errors: string[] } => {
    const errors: string[] = [];

    if (selectedSheets.length === 0) {
      errors.push('请至少选择一个工作表进行拆分');
    }

    if (!fileNamePattern.trim()) {
      errors.push('文件名模式不能为空');
    }

    if (!fileNamePattern.includes('{sheetName}')) {
      errors.push('文件名模式必须包含 {sheetName} 占位符');
    }

    // 检查是否有空工作表被选中
    const emptySheets = selectedSheets.filter(sheetName => {
      const worksheet = worksheets.find(w => w.name === sheetName);
      return worksheet && worksheet.cellCount === 0;
    });

    if (emptySheets.length > 0 && !includeEmptySheets) {
      errors.push(`以下工作表为空：${emptySheets.join(', ')}。请启用"包含空工作表"选项或取消选择这些工作表。`);
    }

    return {
      isValid: errors.length === 0,
      errors
    };
  };

  const handleSplit = () => {
    const validation = validateSettings();
    if (!validation.isValid) {
      return;
    }

    const settings: SplitOptions = {
      selectedSheets,
      fileNamePattern,
      includeEmptySheets,
      preserveFormulas,
      preserveComments,
      outputFormat
    };

    onSplit(settings);
  };

  const validation = validateSettings();
  const selectedWorksheetsInfo = worksheets.filter(w => selectedSheets.includes(w.name));
  const totalCells = selectedWorksheetsInfo.reduce((sum, w) => sum + w.cellCount, 0);
  const hasComplexElements = selectedWorksheetsInfo.some(w => w.hasCharts || w.hasImages);

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h3 className="text-lg font-medium text-gray-900 flex items-center space-x-2">
          <Settings className="h-5 w-5" />
          <span>拆分设置</span>
        </h3>
        
        <div className="flex items-center space-x-2">
          <button
            onClick={onSelectAll}
            className="text-sm text-blue-600 hover:text-blue-800 transition-colors"
            disabled={isProcessing}
          >
            全选
          </button>
          <span className="text-gray-300">|</span>
          <button
            onClick={onDeselectAll}
            className="text-sm text-blue-600 hover:text-blue-800 transition-colors"
            disabled={isProcessing}
          >
            全不选
          </button>
        </div>
      </div>

      {/* 基础设置 */}
      <div className="space-y-4">
        <div>
          <label className="block text-sm font-medium text-gray-700 mb-2">
            文件名模式
          </label>
          <input
            type="text"
            value={fileNamePattern}
            onChange={(e) => setFileNamePattern(e.target.value)}
            className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-transparent"
            placeholder="{sheetName}"
            disabled={isProcessing}
          />
          <div className="mt-1 text-xs text-gray-500">
            可用占位符：{'{sheetName}'} (工作表名), {'{originalName}'} (原文件名), {'{date}'} (当前日期)
          </div>
          {selectedSheets.length > 0 && (
            <div className="mt-2 text-xs text-gray-600">
              预览：{getPreviewFileName(selectedSheets[0])}
            </div>
          )}
        </div>

        <div>
          <label className="block text-sm font-medium text-gray-700 mb-2">
            输出格式
          </label>
          <select
            value={outputFormat}
            onChange={(e) => setOutputFormat(e.target.value as 'xlsx' | 'xls')}
            className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-transparent"
            disabled={isProcessing}
          >
            <option value="xlsx">Excel 2007+ (.xlsx) - 推荐</option>
            <option value="xls">Excel 97-2003 (.xls)</option>
          </select>
        </div>
      </div>

      {/* 高级设置 */}
      <div>
        <button
          onClick={() => setShowAdvanced(!showAdvanced)}
          className="flex items-center space-x-2 text-sm text-gray-600 hover:text-gray-800 transition-colors"
          disabled={isProcessing}
        >
          <span>{showAdvanced ? '收起' : '展开'}高级设置</span>
          <span className={`transform transition-transform ${showAdvanced ? 'rotate-180' : ''}`}>
            ▼
          </span>
        </button>

        {showAdvanced && (
          <div className="mt-4 space-y-3 p-4 bg-gray-50 rounded-lg">
            <div className="flex items-center space-x-3">
              <input
                type="checkbox"
                id="includeEmpty"
                checked={includeEmptySheets}
                onChange={(e) => setIncludeEmptySheets(e.target.checked)}
                className="h-4 w-4 text-blue-600 focus:ring-blue-500 border-gray-300 rounded"
                disabled={isProcessing}
              />
              <label htmlFor="includeEmpty" className="text-sm text-gray-700">
                包含空工作表
              </label>
            </div>

            <div className="flex items-center space-x-3">
              <input
                type="checkbox"
                id="preserveFormulas"
                checked={preserveFormulas}
                onChange={(e) => setPreserveFormulas(e.target.checked)}
                className="h-4 w-4 text-blue-600 focus:ring-blue-500 border-gray-300 rounded"
                disabled={isProcessing}
              />
              <label htmlFor="preserveFormulas" className="text-sm text-gray-700">
                保留公式（推荐）
              </label>
            </div>

            <div className="flex items-center space-x-3">
              <input
                type="checkbox"
                id="preserveComments"
                checked={preserveComments}
                onChange={(e) => setPreserveComments(e.target.checked)}
                className="h-4 w-4 text-blue-600 focus:ring-blue-500 border-gray-300 rounded"
                disabled={isProcessing}
              />
              <label htmlFor="preserveComments" className="text-sm text-gray-700">
                保留批注（推荐）
              </label>
            </div>
          </div>
        )}
      </div>

      {/* 拆分摘要 */}
      {selectedSheets.length > 0 && (
        <div className="p-4 bg-blue-50 border border-blue-200 rounded-lg">
          <h4 className="text-sm font-medium text-blue-900 mb-2 flex items-center space-x-2">
            <FileText className="h-4 w-4" />
            <span>拆分摘要</span>
          </h4>
          <div className="space-y-1 text-sm text-blue-800">
            <p>• 将拆分 {selectedSheets.length} 个工作表</p>
            <p>• 总计 {totalCells.toLocaleString()} 个单元格</p>
            <p>• 输出格式：{outputFormat.toUpperCase()}</p>
            {hasComplexElements && (
              <p className="flex items-center space-x-1">
                <AlertTriangle className="h-4 w-4" />
                <span>包含图表或图片，将尽力保持格式</span>
              </p>
            )}
          </div>
        </div>
      )}

      {/* 错误提示 */}
      {!validation.isValid && (
        <div className="p-4 bg-red-50 border border-red-200 rounded-lg">
          <div className="flex items-start space-x-2">
            <AlertTriangle className="h-5 w-5 text-red-500 mt-0.5" />
            <div>
              <h4 className="text-sm font-medium text-red-900 mb-1">设置错误</h4>
              <ul className="space-y-1 text-sm text-red-800">
                {validation.errors.map((error, index) => (
                  <li key={index}>• {error}</li>
                ))}
              </ul>
            </div>
          </div>
        </div>
      )}

      {/* 拆分按钮 */}
      <div className="flex justify-end">
        <button
          onClick={handleSplit}
          disabled={!validation.isValid || isProcessing}
          className={`
            flex items-center space-x-2 px-6 py-3 rounded-lg font-medium transition-all duration-200
            ${validation.isValid && !isProcessing
              ? 'bg-blue-600 hover:bg-blue-700 text-white shadow-md hover:shadow-lg'
              : 'bg-gray-300 text-gray-500 cursor-not-allowed'
            }
          `}
        >
          {isProcessing ? (
            <>
              <div className="animate-spin rounded-full h-4 w-4 border-b-2 border-white"></div>
              <span>正在拆分...</span>
            </>
          ) : (
            <>
              <Download className="h-4 w-4" />
              <span>开始拆分</span>
            </>
          )}
        </button>
      </div>
    </div>
  );
};

export default SplitSettings;