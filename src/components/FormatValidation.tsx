import React, { useState } from 'react';
import { CheckCircle, AlertTriangle, XCircle, Eye, EyeOff, RefreshCw } from 'lucide-react';

interface ValidationResult {
  isValid: boolean;
  differences: string[];
  warnings: string[];
  summary: {
    cellStylesPreserved: number;
    totalCells: number;
    formulasPreserved: number;
    totalFormulas: number;
    mergedCellsPreserved: number;
    totalMergedCells: number;
  };
}

interface FormatValidationProps {
  validationResults: {
    sheetName: string;
    validation: ValidationResult;
  }[];
  onRevalidate?: (sheetName: string) => void;
  isValidating?: boolean;
}

const FormatValidation: React.FC<FormatValidationProps> = ({
  validationResults,
  onRevalidate,
  isValidating = false
}) => {
  const [expandedSheets, setExpandedSheets] = useState<Set<string>>(new Set());
  const [showDetails, setShowDetails] = useState(false);

  const toggleSheetExpansion = (sheetName: string) => {
    const newExpanded = new Set(expandedSheets);
    if (newExpanded.has(sheetName)) {
      newExpanded.delete(sheetName);
    } else {
      newExpanded.add(sheetName);
    }
    setExpandedSheets(newExpanded);
  };

  const getValidationIcon = (isValid: boolean, hasWarnings: boolean) => {
    if (isValid && !hasWarnings) {
      return <CheckCircle className="h-5 w-5 text-green-500" />;
    } else if (isValid && hasWarnings) {
      return <AlertTriangle className="h-5 w-5 text-yellow-500" />;
    } else {
      return <XCircle className="h-5 w-5 text-red-500" />;
    }
  };

  const getValidationStatus = (isValid: boolean, hasWarnings: boolean) => {
    if (isValid && !hasWarnings) {
      return { text: '完全匹配', color: 'text-green-700' };
    } else if (isValid && hasWarnings) {
      return { text: '基本匹配', color: 'text-yellow-700' };
    } else {
      return { text: '格式差异', color: 'text-red-700' };
    }
  };

  const calculateOverallScore = () => {
    if (validationResults.length === 0) return 0;
    
    const totalScore = validationResults.reduce((sum, result) => {
      const { summary } = result.validation;
      let score = 0;
      
      // 单元格样式得分 (40%)
      if (summary.totalCells > 0) {
        score += (summary.cellStylesPreserved / summary.totalCells) * 40;
      }
      
      // 公式得分 (30%)
      if (summary.totalFormulas > 0) {
        score += (summary.formulasPreserved / summary.totalFormulas) * 30;
      } else {
        score += 30; // 如果没有公式，给满分
      }
      
      // 合并单元格得分 (20%)
      if (summary.totalMergedCells > 0) {
        score += (summary.mergedCellsPreserved / summary.totalMergedCells) * 20;
      } else {
        score += 20; // 如果没有合并单元格，给满分
      }
      
      // 整体验证得分 (10%)
      score += result.validation.isValid ? 10 : 0;
      
      return sum + score;
    }, 0);
    
    return Math.round(totalScore / validationResults.length);
  };

  const overallScore = calculateOverallScore();
  const validSheets = validationResults.filter(r => r.validation.isValid).length;
  const warningSheets = validationResults.filter(r => 
    r.validation.isValid && r.validation.warnings.length > 0
  ).length;
  const errorSheets = validationResults.filter(r => !r.validation.isValid).length;

  if (validationResults.length === 0) {
    return (
      <div className="text-center py-8">
        <CheckCircle className="h-12 w-12 mx-auto text-gray-400 mb-4" />
        <p className="text-gray-500">暂无验证结果</p>
        <p className="text-sm text-gray-400 mt-1">完成拆分后将自动进行格式验证</p>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* 总体评分 */}
      <div className="bg-white border rounded-lg p-6">
        <div className="flex items-center justify-between mb-4">
          <h3 className="text-lg font-medium text-gray-900">格式保持评分</h3>
          
          <div className="flex items-center space-x-4">
            <button
              onClick={() => setShowDetails(!showDetails)}
              className="flex items-center space-x-1 text-sm text-blue-600 hover:text-blue-800 transition-colors"
            >
              {showDetails ? <EyeOff className="h-4 w-4" /> : <Eye className="h-4 w-4" />}
              <span>{showDetails ? '隐藏' : '显示'}详情</span>
            </button>
          </div>
        </div>
        
        <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
          <div className="text-center">
            <div className={`text-3xl font-bold mb-1 ${
              overallScore >= 90 ? 'text-green-600' :
              overallScore >= 70 ? 'text-yellow-600' : 'text-red-600'
            }`}>
              {overallScore}%
            </div>
            <div className="text-sm text-gray-500">总体评分</div>
          </div>
          
          <div className="text-center">
            <div className="text-2xl font-bold text-green-600 mb-1">{validSheets}</div>
            <div className="text-sm text-gray-500">完全匹配</div>
          </div>
          
          <div className="text-center">
            <div className="text-2xl font-bold text-yellow-600 mb-1">{warningSheets}</div>
            <div className="text-sm text-gray-500">有警告</div>
          </div>
          
          <div className="text-center">
            <div className="text-2xl font-bold text-red-600 mb-1">{errorSheets}</div>
            <div className="text-sm text-gray-500">有差异</div>
          </div>
        </div>
        
        <div className="mt-4">
          <div className="w-full bg-gray-200 rounded-full h-2">
            <div 
              className={`h-2 rounded-full transition-all duration-500 ${
                overallScore >= 90 ? 'bg-green-500' :
                overallScore >= 70 ? 'bg-yellow-500' : 'bg-red-500'
              }`}
              style={{ width: `${overallScore}%` }}
            ></div>
          </div>
        </div>
      </div>

      {/* 详细验证结果 */}
      <div className="space-y-3">
        {validationResults.map((result) => {
          const isExpanded = expandedSheets.has(result.sheetName);
          const hasWarnings = result.validation.warnings.length > 0;
          const status = getValidationStatus(result.validation.isValid, hasWarnings);
          
          return (
            <div
              key={result.sheetName}
              className={`border rounded-lg transition-all duration-200 ${
                result.validation.isValid
                  ? hasWarnings
                    ? 'border-yellow-200 bg-yellow-50'
                    : 'border-green-200 bg-green-50'
                  : 'border-red-200 bg-red-50'
              }`}
            >
              <div className="p-4">
                <div className="flex items-center justify-between">
                  <div className="flex items-center space-x-3">
                    {getValidationIcon(result.validation.isValid, hasWarnings)}
                    
                    <div>
                      <span className="font-medium text-gray-900">
                        {result.sheetName}
                      </span>
                      <div className={`text-sm ${status.color}`}>
                        {status.text}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center space-x-2">
                    {onRevalidate && (
                      <button
                        onClick={() => onRevalidate(result.sheetName)}
                        disabled={isValidating}
                        className="p-1 hover:bg-gray-100 rounded transition-colors"
                        title="重新验证"
                      >
                        <RefreshCw className={`h-4 w-4 text-gray-500 ${
                          isValidating ? 'animate-spin' : ''
                        }`} />
                      </button>
                    )}
                    
                    <button
                      onClick={() => toggleSheetExpansion(result.sheetName)}
                      className="p-1 hover:bg-gray-100 rounded transition-colors"
                      title={isExpanded ? '收起详情' : '展开详情'}
                    >
                      {isExpanded ? (
                        <EyeOff className="h-4 w-4 text-gray-500" />
                      ) : (
                        <Eye className="h-4 w-4 text-gray-500" />
                      )}
                    </button>
                  </div>
                </div>

                {/* 快速统计 */}
                {showDetails && (
                  <div className="mt-3 grid grid-cols-2 md:grid-cols-3 gap-3 text-sm">
                    <div>
                      <span className="text-gray-500">单元格样式: </span>
                      <span className="font-medium">
                        {result.validation.summary.cellStylesPreserved}/{result.validation.summary.totalCells}
                      </span>
                    </div>
                    
                    <div>
                      <span className="text-gray-500">公式: </span>
                      <span className="font-medium">
                        {result.validation.summary.formulasPreserved}/{result.validation.summary.totalFormulas}
                      </span>
                    </div>
                    
                    <div>
                      <span className="text-gray-500">合并单元格: </span>
                      <span className="font-medium">
                        {result.validation.summary.mergedCellsPreserved}/{result.validation.summary.totalMergedCells}
                      </span>
                    </div>
                  </div>
                )}
              </div>

              {/* 详细信息 */}
              {isExpanded && (
                <div className="border-t border-gray-200 p-4 bg-white">
                  {/* 警告信息 */}
                  {result.validation.warnings.length > 0 && (
                    <div className="mb-4">
                      <h4 className="text-sm font-medium text-yellow-800 mb-2 flex items-center space-x-1">
                        <AlertTriangle className="h-4 w-4" />
                        <span>警告 ({result.validation.warnings.length})</span>
                      </h4>
                      <ul className="space-y-1 text-sm text-yellow-700">
                        {result.validation.warnings.map((warning, index) => (
                          <li key={index} className="flex items-start space-x-1">
                            <span className="mt-1">•</span>
                            <span>{warning}</span>
                          </li>
                        ))}
                      </ul>
                    </div>
                  )}
                  
                  {/* 差异信息 */}
                  {result.validation.differences.length > 0 && (
                    <div>
                      <h4 className="text-sm font-medium text-red-800 mb-2 flex items-center space-x-1">
                        <XCircle className="h-4 w-4" />
                        <span>发现的差异 ({result.validation.differences.length})</span>
                      </h4>
                      <ul className="space-y-1 text-sm text-red-700">
                        {result.validation.differences.map((diff, index) => (
                          <li key={index} className="flex items-start space-x-1">
                            <span className="mt-1">•</span>
                            <span>{diff}</span>
                          </li>
                        ))}
                      </ul>
                    </div>
                  )}
                  
                  {/* 完全匹配的情况 */}
                  {result.validation.isValid && result.validation.differences.length === 0 && result.validation.warnings.length === 0 && (
                    <div className="text-center py-4">
                      <CheckCircle className="h-8 w-8 mx-auto text-green-500 mb-2" />
                      <p className="text-sm text-green-700 font-medium">格式完全保持，无任何差异</p>
                    </div>
                  )}
                </div>
              )}
            </div>
          );
        })}
      </div>

      {/* 说明信息 */}
      <div className="mt-6 p-4 bg-blue-50 border border-blue-200 rounded-lg">
        <div className="flex items-start space-x-2">
          <div className="text-blue-600 mt-0.5">💡</div>
          <div className="text-sm text-blue-800">
            <p className="font-medium mb-1">验证说明：</p>
            <ul className="space-y-1 text-xs">
              <li>• <strong>完全匹配</strong>：所有格式元素都完美保持</li>
              <li>• <strong>基本匹配</strong>：主要格式保持，但有轻微差异或警告</li>
              <li>• <strong>格式差异</strong>：发现明显的格式丢失或变化</li>
              <li>• 验证涵盖：单元格样式、公式、合并单元格、数字格式等</li>
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
};

export default FormatValidation;