import React, { useState } from 'react';
import { Eye, EyeOff, FileText, Grid, BarChart3 } from 'lucide-react';
import { WorksheetInfo } from '../lib/excel-processor';

interface SheetPreviewProps {
  worksheets: WorksheetInfo[];
  selectedSheets: string[];
  onSheetToggle: (sheetName: string) => void;
  onSelectAll?: () => void;
  onDeselectAll?: () => void;
  onPreviewSheet?: (sheetName: string) => void;
}

const SheetPreview: React.FC<SheetPreviewProps> = ({
  worksheets,
  selectedSheets,
  onSheetToggle,
  onSelectAll,
  onDeselectAll,
  onPreviewSheet
}) => {
  const [expandedSheet, setExpandedSheet] = useState<string | null>(null);

  const formatCellCount = (count: number): string => {
    if (count < 1000) return count.toString();
    if (count < 1000000) return (count / 1000).toFixed(1) + 'K';
    return (count / 1000000).toFixed(1) + 'M';
  };

  const getSheetTypeIcon = (hasCharts: boolean, hasImages: boolean) => {
    if (hasCharts) return <BarChart3 className="h-4 w-4 text-blue-500" />;
    if (hasImages) return <FileText className="h-4 w-4 text-green-500" />;
    return <Grid className="h-4 w-4 text-gray-500" />;
  };

  const toggleSheetExpansion = (sheetName: string) => {
    setExpandedSheet(expandedSheet === sheetName ? null : sheetName);
  };

  const renderPreviewData = (data: any[][]) => {
    if (!data || data.length === 0) {
      return (
        <div className="text-center py-4 text-gray-500">
          <Grid className="h-8 w-8 mx-auto mb-2 opacity-50" />
          <p>暂无数据预览</p>
        </div>
      );
    }

    // 显示前5行和前5列的数据
    const previewRows = data.slice(0, 5);
    const maxCols = Math.min(5, Math.max(...previewRows.map(row => row.length)));

    return (
      <div className="overflow-x-auto">
        <table className="min-w-full text-xs border-collapse">
          <tbody>
            {previewRows.map((row, rowIndex) => (
              <tr key={rowIndex} className={rowIndex === 0 ? 'bg-gray-50' : ''}>
                {Array.from({ length: maxCols }, (_, colIndex) => (
                  <td
                    key={colIndex}
                    className="border border-gray-200 px-2 py-1 max-w-24 truncate"
                    title={row[colIndex]?.toString() || ''}
                  >
                    {row[colIndex]?.toString() || ''}
                  </td>
                ))}
                {maxCols < 5 && (
                  <td className="border border-gray-200 px-2 py-1 text-gray-400">
                    ...
                  </td>
                )}
              </tr>
            ))}
            {data.length > 5 && (
              <tr>
                <td
                  colSpan={maxCols + (maxCols < 5 ? 1 : 0)}
                  className="border border-gray-200 px-2 py-1 text-center text-gray-400"
                >
                  ... 还有 {data.length - 5} 行数据
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    );
  };

  if (worksheets.length === 0) {
    return (
      <div className="text-center py-8">
        <FileText className="h-12 w-12 mx-auto text-gray-400 mb-4" />
        <p className="text-gray-500">请先上传Excel文件</p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h3 className="text-lg font-medium text-gray-900">
          工作表预览 ({worksheets.length} 个工作表)
        </h3>
        <div className="flex items-center space-x-4">
          <div className="text-sm text-gray-500">
            已选择 {selectedSheets.length} 个工作表
          </div>
          <div className="flex items-center space-x-2">
            {onSelectAll && (
              <button
                onClick={onSelectAll}
                className="px-3 py-1 text-sm bg-blue-500 text-white rounded hover:bg-blue-600 transition-colors"
                disabled={selectedSheets.length === worksheets.length}
              >
                全选
              </button>
            )}
            {onDeselectAll && (
              <button
                onClick={onDeselectAll}
                className="px-3 py-1 text-sm bg-gray-500 text-white rounded hover:bg-gray-600 transition-colors"
                disabled={selectedSheets.length === 0}
              >
                全不选
              </button>
            )}
          </div>
        </div>
      </div>

      <div className="space-y-3">
        {worksheets.map((worksheet) => {
          const isSelected = selectedSheets.includes(worksheet.name);
          const isExpanded = expandedSheet === worksheet.name;

          return (
            <div
              key={worksheet.name}
              className={`
                border rounded-lg transition-all duration-200
                ${isSelected ? 'border-blue-500 bg-blue-50' : 'border-gray-200 bg-white'}
              `}
            >
              <div className="p-4">
                <div className="flex items-center justify-between">
                  <div className="flex items-center space-x-3">
                    <input
                      type="checkbox"
                      checked={isSelected}
                      onChange={() => onSheetToggle(worksheet.name)}
                      className="h-4 w-4 text-blue-600 focus:ring-blue-500 border-gray-300 rounded"
                    />
                    
                    <div className="flex items-center space-x-2">
                      {getSheetTypeIcon(worksheet.hasCharts, worksheet.hasImages)}
                      <span className="font-medium text-gray-900">
                        {worksheet.name}
                      </span>
                    </div>
                  </div>

                  <div className="flex items-center space-x-2">
                    <div className="text-sm text-gray-500">
                      {worksheet.rowCount} 行 × {worksheet.colCount} 列
                    </div>
                    
                    {worksheet.cellCount > 0 && (
                      <div className="text-xs bg-gray-100 px-2 py-1 rounded">
                        {formatCellCount(worksheet.cellCount)} 个单元格
                      </div>
                    )}
                    
                    <button
                      onClick={() => toggleSheetExpansion(worksheet.name)}
                      className="p-1 hover:bg-gray-100 rounded transition-colors"
                      title={isExpanded ? '收起预览' : '展开预览'}
                    >
                      {isExpanded ? (
                        <EyeOff className="h-4 w-4 text-gray-500" />
                      ) : (
                        <Eye className="h-4 w-4 text-gray-500" />
                      )}
                    </button>
                  </div>
                </div>

                {worksheet.hasCharts && (
                  <div className="mt-2 text-xs text-blue-600">
                    ⚠️ 包含图表，拆分时将尽力保持格式
                  </div>
                )}
                
                {worksheet.hasImages && (
                  <div className="mt-2 text-xs text-green-600">
                    ⚠️ 包含图片，拆分时将尽力保持格式
                  </div>
                )}
              </div>

              {isExpanded && (
                <div className="border-t border-gray-200 p-4 bg-gray-50">
                  <div className="mb-3">
                    <h4 className="text-sm font-medium text-gray-700 mb-2">
                      数据预览 (前5行×5列)
                    </h4>
                  </div>
                  {renderPreviewData(worksheet.previewData)}
                  
                  {onPreviewSheet && (
                    <div className="mt-3 text-right">
                      <button
                        onClick={() => onPreviewSheet(worksheet.name)}
                        className="text-sm text-blue-600 hover:text-blue-800 transition-colors"
                      >
                        查看完整预览 →
                      </button>
                    </div>
                  )}
                </div>
              )}
            </div>
          );
        })}
      </div>

      <div className="mt-6 p-4 bg-yellow-50 border border-yellow-200 rounded-lg">
        <div className="flex items-start space-x-2">
          <div className="text-yellow-600 mt-0.5">💡</div>
          <div className="text-sm text-yellow-800">
            <p className="font-medium mb-1">格式保持说明：</p>
            <ul className="space-y-1 text-xs">
              <li>• 单元格样式（字体、颜色、边框等）将完全保持</li>
              <li>• 行高、列宽、合并单元格信息将保留</li>
              <li>• 数字格式、日期格式将保持不变</li>
              <li>• 图表和图片将尽力保持（可能需要手动调整）</li>
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
};

export default SheetPreview;