import React from 'react';
import { X, FileSpreadsheet, Download, Settings, CheckCircle } from 'lucide-react';

interface HelpPageProps {
  onClose: () => void;
}

const HelpPage: React.FC<HelpPageProps> = ({ onClose }) => {
  return (
    <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
      <div className="bg-white rounded-lg shadow-xl max-w-4xl max-h-[90vh] overflow-y-auto m-4">
        <div className="sticky top-0 bg-white border-b px-6 py-4 flex justify-between items-center">
          <h2 className="text-2xl font-bold text-gray-800">Excel拆分工具使用帮助</h2>
          <button
            onClick={onClose}
            className="p-2 hover:bg-gray-100 rounded-full transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>
        
        <div className="p-6 space-y-8">
          {/* 工具介绍 */}
          <section>
            <h3 className="text-xl font-semibold mb-4 flex items-center">
              <FileSpreadsheet className="w-6 h-6 mr-2 text-blue-600" />
              工具介绍
            </h3>
            <div className="bg-blue-50 p-4 rounded-lg">
              <p className="text-gray-700 leading-relaxed">
                Excel拆分工具是一个专业的在线工具，可以将包含多个工作表的Excel文件拆分成独立的文件。
                我们的核心优势是<strong>完全保持原有格式</strong>，确保拆分前后所有内容都一模一样，
                包括文字排版、大小、格式、边框样式、条件格式、数据验证等高级元素。
              </p>
            </div>
          </section>

          {/* 使用步骤 */}
          <section>
            <h3 className="text-xl font-semibold mb-4 flex items-center">
              <Settings className="w-6 h-6 mr-2 text-green-600" />
              使用步骤
            </h3>
            <div className="space-y-4">
              <div className="flex items-start space-x-4">
                <div className="bg-blue-100 text-blue-800 rounded-full w-8 h-8 flex items-center justify-center font-semibold text-sm">
                  1
                </div>
                <div>
                  <h4 className="font-semibold text-gray-800">上传Excel文件</h4>
                  <p className="text-gray-600">支持拖拽上传或点击选择，支持.xlsx和.xls格式，文件大小限制50MB</p>
                </div>
              </div>
              
              <div className="flex items-start space-x-4">
                <div className="bg-blue-100 text-blue-800 rounded-full w-8 h-8 flex items-center justify-center font-semibold text-sm">
                  2
                </div>
                <div>
                  <h4 className="font-semibold text-gray-800">预览工作表</h4>
                  <p className="text-gray-600">查看所有工作表信息，包括行列数、单元格数量、是否包含图表和图片等</p>
                </div>
              </div>
              
              <div className="flex items-start space-x-4">
                <div className="bg-blue-100 text-blue-800 rounded-full w-8 h-8 flex items-center justify-center font-semibold text-sm">
                  3
                </div>
                <div>
                  <h4 className="font-semibold text-gray-800">配置拆分设置</h4>
                  <p className="text-gray-600">选择要拆分的工作表，设置文件命名规则和输出格式</p>
                </div>
              </div>
              
              <div className="flex items-start space-x-4">
                <div className="bg-blue-100 text-blue-800 rounded-full w-8 h-8 flex items-center justify-center font-semibold text-sm">
                  4
                </div>
                <div>
                  <h4 className="font-semibold text-gray-800">下载结果</h4>
                  <p className="text-gray-600">支持单个文件下载或批量打包下载，包含格式验证报告</p>
                </div>
              </div>
            </div>
          </section>

          {/* 格式保持特性 */}
          <section>
            <h3 className="text-xl font-semibold mb-4 flex items-center">
              <CheckCircle className="w-6 h-6 mr-2 text-green-600" />
              格式保持特性
            </h3>
            <div className="grid md:grid-cols-2 gap-4">
              <div className="bg-green-50 p-4 rounded-lg">
                <h4 className="font-semibold text-green-800 mb-2">基础格式</h4>
                <ul className="text-sm text-green-700 space-y-1">
                  <li>• 单元格样式（字体、颜色、背景）</li>
                  <li>• 数字格式（货币、百分比、日期）</li>
                  <li>• 边框样式和颜色</li>
                  <li>• 行高和列宽</li>
                </ul>
              </div>
              
              <div className="bg-green-50 p-4 rounded-lg">
                <h4 className="font-semibold text-green-800 mb-2">高级元素</h4>
                <ul className="text-sm text-green-700 space-y-1">
                  <li>• 条件格式规则</li>
                  <li>• 数据验证规则</li>
                  <li>• 合并单元格</li>
                  <li>• 公式和函数</li>
                </ul>
              </div>
              
              <div className="bg-green-50 p-4 rounded-lg">
                <h4 className="font-semibold text-green-800 mb-2">图形对象</h4>
                <ul className="text-sm text-green-700 space-y-1">
                  <li>• 图表和图形</li>
                  <li>• 插入的图片</li>
                  <li>• 形状和绘图对象</li>
                  <li>• 批注和注释</li>
                </ul>
              </div>
              
              <div className="bg-green-50 p-4 rounded-lg">
                <h4 className="font-semibold text-green-800 mb-2">工作簿属性</h4>
                <ul className="text-sm text-green-700 space-y-1">
                  <li>• 文档属性和元数据</li>
                  <li>• VBA宏代码</li>
                  <li>• 自定义属性</li>
                  <li>• 工作表保护设置</li>
                </ul>
              </div>
            </div>
          </section>

          {/* 技术说明 */}
          <section>
            <h3 className="text-xl font-semibold mb-4 flex items-center">
              <Download className="w-6 h-6 mr-2 text-purple-600" />
              技术说明
            </h3>
            <div className="bg-gray-50 p-4 rounded-lg space-y-3">
              <div>
                <h4 className="font-semibold text-gray-800">格式保持技术</h4>
                <p className="text-gray-600 text-sm">
                  使用SheetJS库的完整参数配置，包括cellStyles、cellNF、cellDates、bookVBA等选项，
                  确保所有格式信息在拆分过程中得到完整保留。
                </p>
              </div>
              
              <div>
                <h4 className="font-semibold text-gray-800">格式验证机制</h4>
                <p className="text-gray-600 text-sm">
                  每个拆分后的文件都会进行格式验证，对比原始文件和生成文件的格式一致性，
                  并生成详细的验证报告，确保用户了解格式保持情况。
                </p>
              </div>
              
              <div>
                <h4 className="font-semibold text-gray-800">安全性保障</h4>
                <p className="text-gray-600 text-sm">
                  所有文件处理都在浏览器本地完成，不会上传到服务器，确保您的数据安全和隐私。
                  处理完成后，文件数据会自动清理。
                </p>
              </div>
            </div>
          </section>

          {/* 常见问题 */}
          <section>
            <h3 className="text-xl font-semibold mb-4">常见问题</h3>
            <div className="space-y-4">
              <div className="border-l-4 border-blue-500 pl-4">
                <h4 className="font-semibold text-gray-800">Q: 支持哪些Excel格式？</h4>
                <p className="text-gray-600 text-sm">A: 支持.xlsx（Excel 2007+）和.xls（Excel 97-2003）格式。</p>
              </div>
              
              <div className="border-l-4 border-blue-500 pl-4">
                <h4 className="font-semibold text-gray-800">Q: 文件大小有限制吗？</h4>
                <p className="text-gray-600 text-sm">A: 目前限制单个文件最大50MB，足以处理大多数Excel文件。</p>
              </div>
              
              <div className="border-l-4 border-blue-500 pl-4">
                <h4 className="font-semibold text-gray-800">Q: 拆分后的文件格式会丢失吗？</h4>
                <p className="text-gray-600 text-sm">A: 不会。我们使用专业的格式保持技术，确保所有格式完全一致。</p>
              </div>
              
              <div className="border-l-4 border-blue-500 pl-4">
                <h4 className="font-semibold text-gray-800">Q: 可以自定义文件名吗？</h4>
                <p className="text-gray-600 text-sm">A: 可以。支持使用变量如&#123;sheetName&#125;、&#123;originalName&#125;、&#123;date&#125;来自定义命名规则。</p>
              </div>
            </div>
          </section>

          {/* 联系信息 */}
          <section className="border-t pt-6">
            <div className="text-center text-gray-600">
              <p className="text-sm">
                如有问题或建议，欢迎联系我们。感谢使用Excel拆分工具！
              </p>
            </div>
          </section>
        </div>
      </div>
    </div>
  );
};

export default HelpPage;