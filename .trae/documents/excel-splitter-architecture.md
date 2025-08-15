# Excel拆分工具 - 技术架构文档

## 1. 架构设计

```mermaid
graph TD
  A[用户浏览器] --> B[React前端应用]
  B --> C[SheetJS库]
  B --> D[文件处理模块]
  C --> E[Excel解析]
  D --> F[格式保持]
  D --> G[文件生成]
  
  subgraph "前端层"
    B
    C
    D
  end
  
  subgraph "处理层"
    E
    F
    G
  end
```

## 2. 技术描述

* 前端：React\@18 + TypeScript + Tailwind CSS + Vite

* 文件处理：SheetJS (xlsx) + FileSaver.js

* 构建工具：Vite

* 部署：静态网站托管

## 3. 路由定义

| 路由    | 用途                         |
| ----- | -------------------------- |
| /     | 主页面，包含文件上传、工作表预览、拆分设置和下载功能 |
| /help | 帮助页面，提供使用说明和常见问题解答         |

## 4. 核心模块设计

### 4.1 文件处理模块

**Excel解析功能**

* 使用SheetJS库解析上传的Excel文件

* 提取工作表信息（名称、数据范围、格式）

* 支持.xlsx和.xls格式

**格式保持功能**

* 保持单元格样式（字体、颜色、边框）

* 保持行高列宽设置

* 保持数据格式（数字、日期、文本）

* 保持合并单元格信息

**文件生成功能**

* 为每个选中的工作表创建新的Excel文件

* 使用工作表名称作为文件名

* 生成可下载的文件blob

### 4.2 用户界面模块

**文件上传组件**

```typescript
interface FileUploadProps {
  onFileSelect: (file: File) => void;
  acceptedTypes: string[];
  maxSize: number;
}
```

**工作表预览组件**

```typescript
interface WorksheetPreviewProps {
  worksheets: WorksheetInfo[];
  onSelectionChange: (selected: string[]) => void;
}

interface WorksheetInfo {
  name: string;
  rowCount: number;
  colCount: number;
  preview: any[][];
}
```

**下载管理组件**

```typescript
interface DownloadManagerProps {
  files: GeneratedFile[];
  onDownloadAll: () => void;
  onDownloadSingle: (fileId: string) => void;
}

interface GeneratedFile {
  id: string;
  name: string;
  blob: Blob;
  size: number;
}
```

## 5. 数据流设计

```mermaid
sequenceDiagram
  participant U as 用户
  participant UI as 前端界面
  participant FP as 文件处理器
  participant SJS as SheetJS
  
  U->>UI: 上传Excel文件
  UI->>FP: 传递文件对象
  FP->>SJS: 解析Excel文件
  SJS-->>FP: 返回工作簿数据
  FP-->>UI: 返回工作表信息
  UI-->>U: 显示工作表预览
  
  U->>UI: 选择要拆分的工作表
  UI->>FP: 开始拆分处理
  FP->>SJS: 为每个工作表创建新工作簿
  SJS-->>FP: 生成Excel文件数据
  FP-->>UI: 返回生成的文件
  UI-->>U: 提供下载链接
```

## 6. 关键技术实现

### 6.1 Excel文件解析

```typescript
import * as XLSX from 'xlsx';

const parseExcelFile = (file: File): Promise<XLSX.WorkBook> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        // 完整的格式保持参数配置
        const workbook = XLSX.read(data, {
          type: 'array',
          cellStyles: true,    // 保持单元格样式
          cellNF: true,       // 保持数字格式
          cellDates: true,    // 保持日期格式
          cellHTML: false,    // 避免HTML转换
          sheetStubs: true,   // 保持空单元格
          bookDeps: true,     // 保持依赖关系
          bookFiles: true,    // 保持文件信息
          bookProps: true,    // 保持文档属性
          bookSheets: true,   // 保持工作表信息
          bookVBA: true,      // 保持VBA代码
          password: undefined // 密码保护支持
        });
        resolve(workbook);
      } catch (error) {
        reject(error);
      }
    };
    reader.readAsArrayBuffer(file);
  });
};```

### 6.2 工作表拆分

```typescript
const splitWorksheets = (workbook: XLSX.WorkBook, selectedSheets: string[]) => {
  const files: GeneratedFile[] = [];
  
  selectedSheets.forEach(sheetName => {
    const newWorkbook = XLSX.utils.book_new();
    const worksheet = workbook.Sheets[sheetName];
    
    // 深度复制工作表及其所有格式信息
    const clonedWorksheet = JSON.parse(JSON.stringify(worksheet));
    
    // 复制工作表属性
    if (workbook.Props) {
      newWorkbook.Props = { ...workbook.Props };
    }
    
    // 复制自定义属性
    if (workbook.Custprops) {
      newWorkbook.Custprops = { ...workbook.Custprops };
    }
    
    // 添加工作表到新工作簿
    XLSX.utils.book_append_sheet(newWorkbook, clonedWorksheet, sheetName);
    
    // 复制工作表级别的属性
    if (workbook.Workbook?.Sheets) {
      const sheetIndex = workbook.SheetNames.indexOf(sheetName);
      if (sheetIndex >= 0 && workbook.Workbook.Sheets[sheetIndex]) {
        newWorkbook.Workbook = {
          Sheets: [{ ...workbook.Workbook.Sheets[sheetIndex] }]
        };
      }
    }
    
    // 生成Excel文件，保持所有格式
    const excelBuffer = XLSX.write(newWorkbook, {
      bookType: 'xlsx',
      type: 'array',
      cellStyles: true,     // 保持单元格样式
      cellNF: true,        // 保持数字格式
      cellDates: true,     // 保持日期格式
      sheetStubs: false,   // 输出时不包含空单元格占位符
      bookVBA: true,       // 保持VBA代码
      compression: true    // 启用压缩
    });
    
    const blob = new Blob([excelBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    
    files.push({
      id: sheetName,
      name: `${sheetName}.xlsx`,
      blob,
      size: blob.size
    });
  });
  
  return files;
};```

### 6.3 格式验证机制

```typescript
interface FormatValidationResult {
  isValid: boolean;
  missingElements: string[];
  warnings: string[];
  details: {
    cellStyles: boolean;
    numberFormats: boolean;
    mergedCells: boolean;
    columnWidths: boolean;
    rowHeights: boolean;
    conditionalFormatting: boolean;
    dataValidation: boolean;
    charts: boolean;
    images: boolean;
  };
}

const validateFormatPreservation = (
  originalWorkbook: XLSX.WorkBook,
  generatedWorkbook: XLSX.WorkBook,
  sheetName: string
): FormatValidationResult => {
  const result: FormatValidationResult = {
    isValid: true,
    missingElements: [],
    warnings: [],
    details: {
      cellStyles: false,
      numberFormats: false,
      mergedCells: false,
      columnWidths: false,
      rowHeights: false,
      conditionalFormatting: false,
      dataValidation: false,
      charts: false,
      images: false
    }
  };

  const originalSheet = originalWorkbook.Sheets[sheetName];
  const generatedSheet = generatedWorkbook.Sheets[sheetName];

  // 验证单元格样式
  const originalCells = Object.keys(originalSheet).filter(key => key.match(/^[A-Z]+[0-9]+$/));
  originalCells.forEach(cellRef => {
    const originalCell = originalSheet[cellRef];
    const generatedCell = generatedSheet[cellRef];
    
    if (originalCell?.s && (!generatedCell?.s || 
        JSON.stringify(originalCell.s) !== JSON.stringify(generatedCell.s))) {
      result.missingElements.push(`单元格样式: ${cellRef}`);
      result.isValid = false;
    }
    
    if (originalCell?.z && originalCell.z !== generatedCell?.z) {
      result.missingElements.push(`数字格式: ${cellRef}`);
      result.isValid = false;
    }
  });

  // 验证合并单元格
  if (originalSheet['!merges'] && generatedSheet['!merges']) {
    const originalMerges = JSON.stringify(originalSheet['!merges']);
    const generatedMerges = JSON.stringify(generatedSheet['!merges']);
    result.details.mergedCells = originalMerges === generatedMerges;
    if (!result.details.mergedCells) {
      result.missingElements.push('合并单元格信息');
      result.isValid = false;
    }
  }

  // 验证列宽和行高
  if (originalSheet['!cols'] && generatedSheet['!cols']) {
    result.details.columnWidths = JSON.stringify(originalSheet['!cols']) === JSON.stringify(generatedSheet['!cols']);
  }
  if (originalSheet['!rows'] && generatedSheet['!rows']) {
    result.details.rowHeights = JSON.stringify(originalSheet['!rows']) === JSON.stringify(generatedSheet['!rows']);
  }

  return result;
};
```

### 6.4 高级元素处理

```typescript
// 处理条件格式
const preserveConditionalFormatting = (originalSheet: any, newSheet: any) => {
  if (originalSheet['!conditionalFormatting']) {
    newSheet['!conditionalFormatting'] = JSON.parse(
      JSON.stringify(originalSheet['!conditionalFormatting'])
    );
  }
};

// 处理数据验证
const preserveDataValidation = (originalSheet: any, newSheet: any) => {
  if (originalSheet['!dataValidation']) {
    newSheet['!dataValidation'] = JSON.parse(
      JSON.stringify(originalSheet['!dataValidation'])
    );
  }
};

// 处理图表和图片（注意：SheetJS对图表和图片的支持有限）
const preserveDrawingObjects = (originalWorkbook: XLSX.WorkBook, newWorkbook: XLSX.WorkBook, sheetName: string) => {
  // 复制绘图对象引用
  if (originalWorkbook.Drawings && originalWorkbook.Drawings[sheetName]) {
    if (!newWorkbook.Drawings) newWorkbook.Drawings = {};
    newWorkbook.Drawings[sheetName] = JSON.parse(
      JSON.stringify(originalWorkbook.Drawings[sheetName])
    );
  }
  
  // 复制媒体文件
  if (originalWorkbook.Media) {
    newWorkbook.Media = JSON.parse(JSON.stringify(originalWorkbook.Media));
  }
};

// 增强的工作表拆分函数
const enhancedSplitWorksheets = (workbook: XLSX.WorkBook, selectedSheets: string[]) => {
  const files: GeneratedFile[] = [];
  const validationResults: { [sheetName: string]: FormatValidationResult } = {};
  
  selectedSheets.forEach(sheetName => {
    const newWorkbook = XLSX.utils.book_new();
    const worksheet = workbook.Sheets[sheetName];
    
    // 深度复制工作表
    const clonedWorksheet = JSON.parse(JSON.stringify(worksheet));
    
    // 复制所有工作簿级别属性
    if (workbook.Props) newWorkbook.Props = { ...workbook.Props };
    if (workbook.Custprops) newWorkbook.Custprops = { ...workbook.Custprops };
    if (workbook.Workbook) {
      const sheetIndex = workbook.SheetNames.indexOf(sheetName);
      if (sheetIndex >= 0 && workbook.Workbook.Sheets?.[sheetIndex]) {
        newWorkbook.Workbook = {
          Sheets: [{ ...workbook.Workbook.Sheets[sheetIndex] }]
        };
      }
    }
    
    // 添加工作表
    XLSX.utils.book_append_sheet(newWorkbook, clonedWorksheet, sheetName);
    
    // 处理高级元素
    preserveConditionalFormatting(worksheet, clonedWorksheet);
    preserveDataValidation(worksheet, clonedWorksheet);
    preserveDrawingObjects(workbook, newWorkbook, sheetName);
    
    // 生成文件
    const excelBuffer = XLSX.write(newWorkbook, {
      bookType: 'xlsx',
      type: 'array',
      cellStyles: true,
      cellNF: true,
      cellDates: true,
      sheetStubs: false,
      bookVBA: true,
      compression: true
    });
    
    // 验证格式保持
    const tempWorkbook = XLSX.read(excelBuffer, {
      type: 'array',
      cellStyles: true,
      cellNF: true,
      cellDates: true
    });
    
    validationResults[sheetName] = validateFormatPreservation(workbook, tempWorkbook, sheetName);
    
    const blob = new Blob([excelBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    
    files.push({
      id: sheetName,
      name: `${sheetName}.xlsx`,
      blob,
      size: blob.size,
      validation: validationResults[sheetName]
    });
  });
  
  return { files, validationResults };
};
```

### 6.5 文件下载

```typescript
import { saveAs } from 'file-saver';

const downloadFile = (file: GeneratedFile) => {
  saveAs(file.blob, file.name);
};

const downloadAllFiles = (files: GeneratedFile[]) => {
  // 创建ZIP文件包含所有拆分的Excel文件
  const JSZip = require('jszip');
  const zip = new JSZip();
  
  files.forEach(file => {
    zip.file(file.name, file.blob);
  });
  
  // 添加验证报告
  const validationReport = generateValidationReport(files);
  zip.file('validation-report.txt', validationReport);
  
  zip.generateAsync({ type: 'blob' }).then((content: Blob) => {
    saveAs(content, 'excel-split-files.zip');
  });
};

const generateValidationReport = (files: GeneratedFile[]): string => {
  let report = 'Excel拆分格式验证报告\n';
  report += '='.repeat(50) + '\n\n';
  
  files.forEach(file => {
    if (file.validation) {
      report += `文件: ${file.name}\n`;
      report += `验证状态: ${file.validation.isValid ? '✓ 通过' : '✗ 失败'}\n`;
      
      if (file.validation.missingElements.length > 0) {
        report += '缺失元素:\n';
        file.validation.missingElements.forEach(element => {
          report += `  - ${element}\n`;
        });
      }
      
      if (file.validation.warnings.length > 0) {
        report += '警告:\n';
        file.validation.warnings.forEach(warning => {
          report += `  - ${warning}\n`;
        });
      }
      
      report += '\n';
    }
  });
  
  return report;
};```

