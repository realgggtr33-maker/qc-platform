import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { Globe, Plus, Save, Download, CheckCircle, XCircle, ClipboardList, Link as LinkIcon, Trash2, Settings, Code } from 'lucide-react';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';
// @ts-ignore
import appTsxRaw from './App.tsx?raw';

type Language = 'zh' | 'en' | 'vi';

const translations = {
  zh: {
    title: "QC检验记录平台",
    tabBinding: "产品关键信息绑定",
    tabInspection: "检验产品记录",
    modelName: "Model名称",
    expectedBarcode: "关键信息条码",
    customer: "客户",
    addModel: "添加Model",
    selectModel: "选择Model",
    scanBarcode: "扫描条码",
    barcodeMatch: "条码匹配",
    barcodeMismatch: "条码不匹配",
    inspectionQty: "检验数量",
    palletQty: "栈板数量",
    productionLine: "生产线体",
    judgment: "检验判定",
    status: "生产状态",
    statusNormal: "正常",
    statusRepair: "维修",
    statusRework: "重工",
    shippingCustomer: "出货客户",
    saveRecord: "保存记录",
    exportExcel: "导出Excel",
    records: "检验记录",
    ok: "OK",
    ng: "NG",
    language: "语言",
    pleaseSelect: "请选择",
    time: "时间",
    boundModels: "已绑定Model列表",
    delete: "删除",
    noData: "暂无数据",
    success: "保存成功",
    fillAll: "请填写完整信息",
    barcodeEmpty: "请先扫描条码",
    ngReason: "NG原因",
    duplicate: "重码",
    duplicateWarning: "注意：该条码已存在！",
    tabQcInfo: "QC信息配置",
    ipqcInspector: "IPQC检验员",
    ngHandling: "NG处理方式",
    addInspector: "添加检验员",
    addNgReason: "添加NG原因",
    addNgHandling: "添加处理方式",
    inspectorList: "检验员列表",
    ngReasonList: "NG原因列表",
    ngHandlingList: "处理方式列表",
    name: "名称",
    barcodeLength: "条码位数",
    lengthMatch: "位数匹配",
    lengthMismatch: "位数不匹配",
    barcodeInvalid: "条码内容或位数不符合要求",
    downloadSource: "下载源码"
  },
  en: {
    title: "QC Inspection Record Platform",
    tabBinding: "Product Key Info Binding",
    tabInspection: "Inspection Product Record",
    modelName: "Model Name",
    expectedBarcode: "Key Info Barcode",
    customer: "Customer",
    addModel: "Add Model",
    selectModel: "Select Model",
    scanBarcode: "Scan Barcode",
    barcodeMatch: "Barcode Matched",
    barcodeMismatch: "Barcode Mismatched",
    inspectionQty: "Inspection Qty",
    palletQty: "Pallet Qty",
    productionLine: "Production Line",
    judgment: "Judgment",
    status: "Production Status",
    statusNormal: "Normal",
    statusRepair: "Repair",
    statusRework: "Rework",
    shippingCustomer: "Shipping Customer",
    saveRecord: "Save Record",
    exportExcel: "Export Excel",
    records: "Inspection Records",
    ok: "OK",
    ng: "NG",
    language: "Language",
    pleaseSelect: "Please Select",
    time: "Time",
    boundModels: "Bound Models List",
    delete: "Delete",
    noData: "No Data",
    success: "Saved Successfully",
    fillAll: "Please fill in all fields",
    barcodeEmpty: "Please scan barcode first",
    ngReason: "NG Reason",
    duplicate: "Duplicate",
    duplicateWarning: "Warning: Barcode already exists!",
    tabQcInfo: "QC Info Config",
    ipqcInspector: "IPQC Inspector",
    ngHandling: "NG Handling",
    addInspector: "Add Inspector",
    addNgReason: "Add NG Reason",
    addNgHandling: "Add Handling",
    inspectorList: "Inspector List",
    ngReasonList: "NG Reason List",
    ngHandlingList: "Handling List",
    name: "Name",
    barcodeLength: "Barcode Length",
    lengthMatch: "Length Matched",
    lengthMismatch: "Length Mismatched",
    barcodeInvalid: "Barcode content or length invalid",
    downloadSource: "Download Source"
  },
  vi: {
    title: "Nền tảng Ghi nhận Kiểm tra QC",
    tabBinding: "Liên kết Thông tin Sản phẩm",
    tabInspection: "Ghi nhận Kiểm tra Sản phẩm",
    modelName: "Tên Model",
    expectedBarcode: "Mã vạch Thông tin",
    customer: "Khách hàng",
    addModel: "Thêm Model",
    selectModel: "Chọn Model",
    scanBarcode: "Quét Mã vạch",
    barcodeMatch: "Mã vạch Khớp",
    barcodeMismatch: "Mã vạch Không khớp",
    inspectionQty: "SL Kiểm tra",
    palletQty: "SL Pallet",
    productionLine: "Dây chuyền",
    judgment: "Đánh giá",
    status: "Trạng thái Sản xuất",
    statusNormal: "Bình thường",
    statusRepair: "Sửa chữa",
    statusRework: "Làm lại",
    shippingCustomer: "Khách hàng Giao",
    saveRecord: "Lưu Ghi nhận",
    exportExcel: "Xuất Excel",
    records: "Hồ sơ Kiểm tra",
    ok: "OK",
    ng: "NG",
    language: "Ngôn ngữ",
    pleaseSelect: "Vui lòng chọn",
    time: "Thời gian",
    boundModels: "Danh sách Model đã liên kết",
    delete: "Xóa",
    noData: "Không có dữ liệu",
    success: "Lưu thành công",
    fillAll: "Vui lòng điền đầy đủ thông tin",
    barcodeEmpty: "Vui lòng quét mã vạch trước",
    ngReason: "Lý do NG",
    duplicate: "Trùng lặp",
    duplicateWarning: "Cảnh báo: Mã vạch đã tồn tại!",
    tabQcInfo: "Cấu hình Thông tin QC",
    ipqcInspector: "Người kiểm tra IPQC",
    ngHandling: "Xử lý NG",
    addInspector: "Thêm Người kiểm tra",
    addNgReason: "Thêm Lý do NG",
    addNgHandling: "Thêm Cách xử lý",
    inspectorList: "DS Người kiểm tra",
    ngReasonList: "DS Lý do NG",
    ngHandlingList: "DS Cách xử lý",
    name: "Tên",
    barcodeLength: "Độ dài mã vạch",
    lengthMatch: "Độ dài khớp",
    lengthMismatch: "Độ dài không khớp",
    barcodeInvalid: "Nội dung hoặc độ dài mã vạch không hợp lệ",
    downloadSource: "Tải mã nguồn"
  }
};

interface ModelInfo {
  id: string;
  name: string;
  expectedBarcode: string;
  barcodeLength: number;
  customer: string;
}

interface InspectionRecord {
  id: string;
  modelId: string;
  modelName: string;
  scannedBarcode: string;
  isBarcodeMatch: boolean;
  inspectionQty: number;
  palletQty: number;
  line: string;
  judgment: 'OK' | 'NG';
  status: 'Normal' | 'Repair' | 'Rework';
  shippingCustomer: string;
  timestamp: string;
  ngReason?: string;
  ngHandling?: string;
  ipqcInspector: string;
  isDuplicate?: boolean;
}

export default function App() {
  const [lang, setLang] = useState<Language>('zh');
  const t = translations[lang];
  const [activeTab, setActiveTab] = useState<'binding' | 'inspection' | 'qcInfo'>('binding');

  const [models, setModels] = useState<ModelInfo[]>(() => {
    const saved = localStorage.getItem('qc_models');
    return saved ? JSON.parse(saved) : [];
  });
  const [records, setRecords] = useState<InspectionRecord[]>(() => {
    const saved = localStorage.getItem('qc_records');
    return saved ? JSON.parse(saved) : [];
  });

  // QC Info State
  const [inspectors, setInspectors] = useState<string[]>(() => {
    const saved = localStorage.getItem('qc_inspectors');
    return saved ? JSON.parse(saved) : [];
  });
  const [ngReasons, setNgReasons] = useState<string[]>(() => {
    const saved = localStorage.getItem('qc_ngReasons');
    return saved ? JSON.parse(saved) : [];
  });
  const [ngHandlings, setNgHandlings] = useState<string[]>(() => {
    const saved = localStorage.getItem('qc_ngHandlings');
    return saved ? JSON.parse(saved) : [];
  });

  useEffect(() => { localStorage.setItem('qc_models', JSON.stringify(models)); }, [models]);
  useEffect(() => { localStorage.setItem('qc_records', JSON.stringify(records)); }, [records]);
  useEffect(() => { localStorage.setItem('qc_inspectors', JSON.stringify(inspectors)); }, [inspectors]);
  useEffect(() => { localStorage.setItem('qc_ngReasons', JSON.stringify(ngReasons)); }, [ngReasons]);
  useEffect(() => { localStorage.setItem('qc_ngHandlings', JSON.stringify(ngHandlings)); }, [ngHandlings]);

  const [newInspector, setNewInspector] = useState('');
  const [newNgReason, setNewNgReason] = useState('');
  const [newNgHandling, setNewNgHandling] = useState('');

  // Binding Form State
  const [bName, setBName] = useState('');
  const [bBarcode, setBBarcode] = useState('');
  const [bBarcodeLength, setBBarcodeLength] = useState('');
  const [bCustomer, setBCustomer] = useState('');

  // Inspection Form State
  const [iModelId, setIModelId] = useState('');
  const [iBarcode, setIBarcode] = useState('');
  const [iInspectionQty, setIInspectionQty] = useState('');
  const [iPalletQty, setIPalletQty] = useState('');
  const [iLine, setILine] = useState('');
  const [iJudgment, setIJudgment] = useState<'OK' | 'NG'>('OK');
  const [iStatus, setIStatus] = useState<'Normal' | 'Repair' | 'Rework'>('Normal');
  const [iNgReason, setINgReason] = useState('');
  const [iNgHandling, setINgHandling] = useState('');
  const [iInspector, setIInspector] = useState('');

  const handleAddModel = () => {
    if (!bName || !bBarcode || !bBarcodeLength || !bCustomer) {
      alert(t.fillAll);
      return;
    }
    setModels([...models, {
      id: Date.now().toString(),
      name: bName,
      expectedBarcode: bBarcode,
      barcodeLength: Number(bBarcodeLength),
      customer: bCustomer
    }]);
    setBName('');
    setBBarcode('');
    setBBarcodeLength('');
    setBCustomer('');
  };

  const handleDeleteModel = (id: string) => {
    setModels(models.filter(m => m.id !== id));
    if (iModelId === id) setIModelId('');
  };

  const selectedModel = models.find(m => m.id === iModelId);
  const isMatch = selectedModel && iBarcode ? iBarcode.includes(selectedModel.expectedBarcode) : null;
  const isLengthMatch = selectedModel && iBarcode ? iBarcode.length === selectedModel.barcodeLength : null;

  const handleSaveRecord = () => {
    if (!iModelId || !iBarcode || !iInspectionQty || !iPalletQty || !iLine || !iInspector) {
      alert(t.fillAll);
      return;
    }
    if (isMatch === null || isLengthMatch === null) {
      alert(t.barcodeEmpty);
      return;
    }
    if (!isMatch || !isLengthMatch) {
      alert(t.barcodeInvalid);
      return;
    }

    const isDuplicate = records.some(r => r.scannedBarcode === iBarcode);

    const newRecord: InspectionRecord = {
      id: Date.now().toString(),
      modelId: iModelId,
      modelName: selectedModel!.name,
      scannedBarcode: iBarcode,
      isBarcodeMatch: isMatch,
      inspectionQty: Number(iInspectionQty),
      palletQty: Number(iPalletQty),
      line: iLine,
      judgment: iJudgment,
      status: iStatus,
      shippingCustomer: selectedModel!.customer,
      timestamp: new Date().toLocaleString(),
      ngReason: iJudgment === 'NG' ? iNgReason : '',
      ngHandling: iJudgment === 'NG' ? iNgHandling : '',
      ipqcInspector: iInspector,
      isDuplicate
    };

    setRecords([newRecord, ...records]);
    
    // Reset fields except model and line for convenience
    setIBarcode('');
    setIInspectionQty('');
    setIPalletQty('');
    setINgReason('');
    setINgHandling('');
    // Keep iLine, iJudgment, iStatus, iInspector for faster entry
    alert(t.success);
  };

  const handleExportExcel = () => {
    const dataToExport = records.map(r => ({
      [t.time]: r.timestamp,
      [t.modelName]: r.modelName,
      [t.scanBarcode]: r.scannedBarcode,
      [t.barcodeMatch]: r.isBarcodeMatch ? t.ok : t.ng,
      [t.inspectionQty]: r.inspectionQty,
      [t.palletQty]: r.palletQty,
      [t.productionLine]: r.line,
      [t.judgment]: r.judgment,
      [t.status]: r.status === 'Normal' ? t.statusNormal : r.status === 'Repair' ? t.statusRepair : t.statusRework,
      [t.ngReason]: r.ngReason || '',
      [t.ngHandling]: r.ngHandling || '',
      [t.ipqcInspector]: r.ipqcInspector,
      [t.shippingCustomer]: r.shippingCustomer,
      [t.duplicate]: r.isDuplicate ? 'Yes' : 'No',
    }));

    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Records");
    XLSX.writeFile(wb, "QC_Records.xlsx");
  };

  const handleDownloadSource = async () => {
    const zip = new JSZip();

    // package.json
    zip.file('package.json', JSON.stringify({
      "name": "qc-inspection-platform",
      "private": true,
      "version": "1.0.0",
      "type": "module",
      "scripts": {
        "dev": "vite",
        "build": "vite build",
        "preview": "vite preview"
      },
      "dependencies": {
        "lucide-react": "^0.546.0",
        "react": "^19.0.0",
        "react-dom": "^19.0.0",
        "xlsx": "^0.18.5",
        "vite": "^6.2.0",
        "@vitejs/plugin-react": "^5.0.4",
        "tailwindcss": "^4.1.14",
        "@tailwindcss/vite": "^4.1.14",
        "typescript": "~5.8.2",
        "jszip": "^3.10.1",
        "file-saver": "^2.0.5"
      },
      "devDependencies": {
        "@types/react": "^19.0.0",
        "@types/react-dom": "^19.0.0",
        "@types/file-saver": "^2.0.7"
      }
    }, null, 2));

    // index.html
    zip.file('index.html', `<!doctype html>
<html lang="en">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>QC Inspection Record Platform</title>
  </head>
  <body>
    <div id="root"></div>
    <script type="module" src="/src/main.tsx"></script>
  </body>
</html>`);

    // vite.config.ts
    zip.file('vite.config.ts', `import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

export default defineConfig({
  plugins: [react(), tailwindcss()],
})`);

    // tsconfig.json
    zip.file('tsconfig.json', `{
  "compilerOptions": {
    "target": "ES2020",
    "useDefineForClassFields": true,
    "lib": ["ES2020", "DOM", "DOM.Iterable"],
    "module": "ESNext",
    "skipLibCheck": true,
    "moduleResolution": "bundler",
    "allowImportingTsExtensions": true,
    "resolveJsonModule": true,
    "isolatedModules": true,
    "noEmit": true,
    "jsx": "react-jsx",
    "strict": true,
    "noUnusedLocals": true,
    "noUnusedParameters": true,
    "noFallthroughCasesInSwitch": true
  },
  "include": ["src"],
  "references": [{ "path": "./tsconfig.node.json" }]
}`);

    // tsconfig.node.json
    zip.file('tsconfig.node.json', `{
  "compilerOptions": {
    "composite": true,
    "skipLibCheck": true,
    "module": "ESNext",
    "moduleResolution": "bundler",
    "allowSyntheticDefaultImports": true
  },
  "include": ["vite.config.ts"]
}`);

    // src/main.tsx
    zip.folder('src')?.file('main.tsx', `import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App.tsx'
import './index.css'

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
)`);

    // src/index.css
    zip.folder('src')?.file('index.css', `@import "tailwindcss";`);

    // Fetch the current App.tsx content
    try {
      zip.folder('src')?.file('App.tsx', appTsxRaw);
    } catch (error) {
      console.error('Failed to add App.tsx', error);
      alert('Failed to generate source code. Please try again.');
      return;
    }

    // README.md
    zip.file('README.md', `# QC Inspection Record Platform

## 本地运行指南

1. 确保您的电脑已安装 Node.js。
2. 在此文件夹中打开终端 (Terminal)。
3. 运行 \`npm install\` 安装依赖。
4. 运行 \`npm run dev\` 启动本地开发服务器。
5. 在浏览器中打开终端显示的本地链接。

## Vercel 免费部署指南（解决 vite: command not found 错误）

出现 \`vite: command not found\` 错误，**100% 是因为 GitHub 仓库的目录层级不对**，导致 Vercel 找不到 \`package.json\` 文件，从而跳过了 \`npm install\` 安装步骤。

请**严格按照以下步骤**操作：

### 第一步：正确上传代码到 GitHub
1. 解压您下载的 \`qc-platform-source.zip\` 文件。
2. 打开解压后的文件夹，您应该能**直接看到** \`package.json\`、\`index.html\`、\`src\` 文件夹等内容。
3. **关键点：** 请将这些文件**直接**上传到您的 GitHub 仓库的**根目录**。
   - ❌ 错误做法：仓库打开后，里面只有一个名为 \`qc-platform-source\` 的文件夹，点进去才是代码。
   - ✅ 正确做法：仓库打开后，直接就能看到 \`package.json\` 和 \`src\` 文件夹。

### 第二步：在 Vercel 中部署
1. 登录 [Vercel](https://vercel.com/)。
2. 点击右上角的 **"Add New..."** -> **"Project"**。
3. 找到您刚才上传的 GitHub 仓库，点击 **"Import"**。
4. **检查配置（非常重要）：**
   - **Framework Preset**: 必须显示为 \`Vite\`（如果您的代码在根目录，Vercel 会自动识别）。
   - **Root Directory**: 保持默认的 \`./\` 即可（如果您的代码不小心放在了子文件夹里，请点击 Edit 选择那个子文件夹）。
   - **Build Command**: 保持默认的 \`vite build\` 或 \`npm run build\`。
   - **Output Directory**: 保持默认的 \`dist\`。
5. 点击 **"Deploy"** 按钮。
6. 等待 1-2 分钟，部署成功后，Vercel 会为您生成一个永久访问的网址！`);

    // .gitignore
    zip.file('.gitignore', `node_modules
dist
.env
.env.*
.DS_Store`);

    const content = await zip.generateAsync({ type: 'blob' });
    saveAs(content, 'qc-platform-source.zip');
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 shadow-sm sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="bg-indigo-600 p-2 rounded-lg">
              <ClipboardList className="w-6 h-6 text-white" />
            </div>
            <h1 className="text-xl font-semibold text-slate-800 tracking-tight">{t.title}</h1>
          </div>
          
          <div className="flex items-center gap-4">
            <button
              onClick={handleDownloadSource}
              className="flex items-center gap-2 text-sm font-medium text-indigo-600 bg-indigo-50 hover:bg-indigo-100 px-3 py-1.5 rounded-full transition-colors"
              title="Download source code to deploy yourself"
            >
              <Code className="w-4 h-4" />
              <span className="hidden sm:inline">{t.downloadSource}</span>
            </button>
            <div className="flex items-center gap-2 text-sm font-medium text-slate-600 bg-slate-100 px-3 py-1.5 rounded-full">
              <Globe className="w-4 h-4" />
              <select 
                value={lang} 
                onChange={(e) => setLang(e.target.value as Language)}
                className="bg-transparent border-none focus:ring-0 cursor-pointer outline-none"
              >
                <option value="zh">中文</option>
                <option value="en">English</option>
                <option value="vi">Tiếng Việt</option>
              </select>
            </div>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        
        {/* Tabs */}
        <div className="flex space-x-1 bg-slate-200/50 p-1 rounded-xl mb-8 max-w-2xl">
          <button
            onClick={() => setActiveTab('binding')}
            className={`flex-1 flex items-center justify-center gap-2 py-2.5 text-sm font-medium rounded-lg transition-all ${
              activeTab === 'binding' 
                ? 'bg-white text-indigo-600 shadow-sm' 
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-200/50'
            }`}
          >
            <LinkIcon className="w-4 h-4" />
            {t.tabBinding}
          </button>
          <button
            onClick={() => setActiveTab('inspection')}
            className={`flex-1 flex items-center justify-center gap-2 py-2.5 text-sm font-medium rounded-lg transition-all ${
              activeTab === 'inspection' 
                ? 'bg-white text-indigo-600 shadow-sm' 
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-200/50'
            }`}
          >
            <CheckCircle className="w-4 h-4" />
            {t.tabInspection}
          </button>
          <button
            onClick={() => setActiveTab('qcInfo')}
            className={`flex-1 flex items-center justify-center gap-2 py-2.5 text-sm font-medium rounded-lg transition-all ${
              activeTab === 'qcInfo' 
                ? 'bg-white text-indigo-600 shadow-sm' 
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-200/50'
            }`}
          >
            <Settings className="w-4 h-4" />
            {t.tabQcInfo}
          </button>
        </div>

        {/* Tab Content */}
        {activeTab === 'binding' && (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
            {/* Binding Form */}
            <div className="lg:col-span-1">
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
                <h2 className="text-lg font-semibold mb-6 flex items-center gap-2">
                  <Plus className="w-5 h-5 text-indigo-500" />
                  {t.addModel}
                </h2>
                <div className="space-y-4">
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.modelName}</label>
                    <input 
                      type="text" 
                      value={bName}
                      onChange={e => setBName(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                      placeholder={t.modelName}
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.expectedBarcode}</label>
                    <input 
                      type="text" 
                      value={bBarcode}
                      onChange={e => setBBarcode(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all font-mono"
                      placeholder={t.expectedBarcode}
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.barcodeLength}</label>
                    <input 
                      type="number" 
                      value={bBarcodeLength}
                      onChange={e => setBBarcodeLength(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                      placeholder={t.barcodeLength}
                      min="1"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.customer}</label>
                    <input 
                      type="text" 
                      value={bCustomer}
                      onChange={e => setBCustomer(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                      placeholder={t.customer}
                    />
                  </div>
                  <button 
                    onClick={handleAddModel}
                    className="w-full mt-2 bg-indigo-600 hover:bg-indigo-700 text-white font-medium py-2.5 rounded-xl transition-colors flex items-center justify-center gap-2"
                  >
                    <Save className="w-4 h-4" />
                    {t.saveRecord}
                  </button>
                </div>
              </div>
            </div>

            {/* Bound Models List */}
            <div className="lg:col-span-2">
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="px-6 py-5 border-b border-slate-200">
                  <h2 className="text-lg font-semibold text-slate-800">{t.boundModels}</h2>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 text-slate-500 text-sm uppercase tracking-wider">
                        <th className="px-6 py-3 font-medium">{t.modelName}</th>
                        <th className="px-6 py-3 font-medium">{t.expectedBarcode}</th>
                        <th className="px-6 py-3 font-medium">{t.barcodeLength}</th>
                        <th className="px-6 py-3 font-medium">{t.customer}</th>
                        <th className="px-6 py-3 font-medium text-right">{t.delete}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {models.length === 0 ? (
                        <tr>
                          <td colSpan={5} className="px-6 py-8 text-center text-slate-500">
                            {t.noData}
                          </td>
                        </tr>
                      ) : (
                        models.map(m => (
                          <tr key={m.id} className="hover:bg-slate-50 transition-colors">
                            <td className="px-6 py-4 font-medium text-slate-900">{m.name}</td>
                            <td className="px-6 py-4 font-mono text-sm text-slate-600">{m.expectedBarcode}</td>
                            <td className="px-6 py-4 text-slate-600">{m.barcodeLength}</td>
                            <td className="px-6 py-4 text-slate-600">{m.customer}</td>
                            <td className="px-6 py-4 text-right">
                              <button 
                                onClick={() => handleDeleteModel(m.id)}
                                className="text-red-500 hover:text-red-700 p-2 rounded-lg hover:bg-red-50 transition-colors"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'inspection' && (
          <div className="grid grid-cols-1 xl:grid-cols-12 gap-8">
            {/* Inspection Form */}
            <div className="xl:col-span-4">
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
                <h2 className="text-lg font-semibold mb-6 flex items-center gap-2">
                  <ClipboardList className="w-5 h-5 text-indigo-500" />
                  {t.tabInspection}
                </h2>
                
                <div className="space-y-5">
                  {/* Inspector Selection */}
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.ipqcInspector}</label>
                    <select 
                      value={iInspector}
                      onChange={e => setIInspector(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all bg-white"
                    >
                      <option value="">{t.pleaseSelect}</option>
                      {inspectors.map((ins, idx) => (
                        <option key={idx} value={ins}>{ins}</option>
                      ))}
                    </select>
                  </div>

                  {/* Model Selection */}
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.selectModel}</label>
                    <select 
                      value={iModelId}
                      onChange={e => setIModelId(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all bg-white"
                    >
                      <option value="">{t.pleaseSelect}</option>
                      {models.map(m => (
                        <option key={m.id} value={m.id}>{m.name} ({m.customer})</option>
                      ))}
                    </select>
                  </div>

                  {/* Barcode Scanning */}
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.scanBarcode}</label>
                    <div className="relative">
                      <input 
                        type="text" 
                        value={iBarcode}
                        onChange={e => setIBarcode(e.target.value)}
                        disabled={!iModelId}
                        className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all font-mono disabled:bg-slate-100 disabled:cursor-not-allowed"
                        placeholder={t.scanBarcode}
                        autoFocus
                      />
                      {iBarcode && selectedModel && (
                        <div className="absolute right-3 top-1/2 -translate-y-1/2">
                          {isMatch && isLengthMatch ? (
                            <CheckCircle className="w-5 h-5 text-emerald-500" />
                          ) : (
                            <XCircle className="w-5 h-5 text-red-500" />
                          )}
                        </div>
                      )}
                    </div>
                    {iBarcode && selectedModel && (
                      <div className="mt-2 space-y-1">
                        <p className={`text-sm font-medium flex items-center gap-1 ${isMatch ? 'text-emerald-600' : 'text-red-600'}`}>
                          {isMatch ? <CheckCircle className="w-4 h-4"/> : <XCircle className="w-4 h-4"/>}
                          {isMatch ? t.barcodeMatch : t.barcodeMismatch}
                        </p>
                        <p className={`text-sm font-medium flex items-center gap-1 ${isLengthMatch ? 'text-emerald-600' : 'text-red-600'}`}>
                          {isLengthMatch ? <CheckCircle className="w-4 h-4"/> : <XCircle className="w-4 h-4"/>}
                          {isLengthMatch ? t.lengthMatch : t.lengthMismatch}
                        </p>
                      </div>
                    )}
                  </div>

                  <div className="grid grid-cols-2 gap-4">
                    <div>
                      <label className="block text-sm font-medium text-slate-700 mb-1">{t.inspectionQty}</label>
                      <input 
                        type="number" 
                        value={iInspectionQty}
                        onChange={e => setIInspectionQty(e.target.value)}
                        className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                        min="0"
                      />
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-slate-700 mb-1">{t.palletQty}</label>
                      <input 
                        type="number" 
                        value={iPalletQty}
                        onChange={e => setIPalletQty(e.target.value)}
                        className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                        min="0"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.productionLine}</label>
                    <input 
                      type="text" 
                      value={iLine}
                      onChange={e => setILine(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                    />
                  </div>

                  <div className="grid grid-cols-2 gap-4">
                    <div>
                      <label className="block text-sm font-medium text-slate-700 mb-1">{t.judgment}</label>
                      <select 
                        value={iJudgment}
                        onChange={e => setIJudgment(e.target.value as 'OK'|'NG')}
                        className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all bg-white"
                      >
                        <option value="OK">{t.ok}</option>
                        <option value="NG">{t.ng}</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-slate-700 mb-1">{t.status}</label>
                      <select 
                        value={iStatus}
                        onChange={e => setIStatus(e.target.value as 'Normal'|'Repair'|'Rework')}
                        className="w-full px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all bg-white"
                      >
                        <option value="Normal">{t.statusNormal}</option>
                        <option value="Repair">{t.statusRepair}</option>
                        <option value="Rework">{t.statusRework}</option>
                      </select>
                    </div>
                  </div>

                  {iJudgment === 'NG' && (
                    <div className="space-y-4 p-4 bg-red-50 rounded-xl border border-red-100">
                      <div>
                        <label className="block text-sm font-medium text-red-800 mb-1">{t.ngReason}</label>
                        <select 
                          value={iNgReason}
                          onChange={e => setINgReason(e.target.value)}
                          className="w-full px-4 py-2 border border-red-300 rounded-xl focus:ring-2 focus:ring-red-500 focus:border-red-500 outline-none transition-all bg-white"
                        >
                          <option value="">{t.pleaseSelect}</option>
                          {ngReasons.map((reason, idx) => (
                            <option key={idx} value={reason}>{reason}</option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block text-sm font-medium text-red-800 mb-1">{t.ngHandling}</label>
                        <select 
                          value={iNgHandling}
                          onChange={e => setINgHandling(e.target.value)}
                          className="w-full px-4 py-2 border border-red-300 rounded-xl focus:ring-2 focus:ring-red-500 focus:border-red-500 outline-none transition-all bg-white"
                        >
                          <option value="">{t.pleaseSelect}</option>
                          {ngHandlings.map((handling, idx) => (
                            <option key={idx} value={handling}>{handling}</option>
                          ))}
                        </select>
                      </div>
                    </div>
                  )}

                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">{t.shippingCustomer}</label>
                    <input 
                      type="text" 
                      value={selectedModel ? selectedModel.customer : ''}
                      disabled
                      className="w-full px-4 py-2 border border-slate-200 rounded-xl bg-slate-50 text-slate-500 cursor-not-allowed"
                    />
                  </div>

                  <button 
                    onClick={handleSaveRecord}
                    className="w-full mt-4 bg-indigo-600 hover:bg-indigo-700 text-white font-medium py-2.5 rounded-xl transition-colors flex items-center justify-center gap-2"
                  >
                    <Save className="w-4 h-4" />
                    {t.saveRecord}
                  </button>
                </div>
              </div>
            </div>

            {/* Records Table */}
            <div className="xl:col-span-8">
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden flex flex-col h-full">
                <div className="px-6 py-5 border-b border-slate-200 flex items-center justify-between bg-slate-50/50">
                  <h2 className="text-lg font-semibold text-slate-800">{t.records}</h2>
                  <button 
                    onClick={handleExportExcel}
                    disabled={records.length === 0}
                    className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-emerald-300 text-white px-4 py-2 rounded-lg text-sm font-medium transition-colors"
                  >
                    <Download className="w-4 h-4" />
                    {t.exportExcel}
                  </button>
                </div>
                <div className="overflow-x-auto flex-1">
                  <table className="w-full text-left border-collapse whitespace-nowrap">
                    <thead>
                      <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider border-b border-slate-200">
                        <th className="px-4 py-3 font-medium">{t.time}</th>
                        <th className="px-4 py-3 font-medium">{t.modelName}</th>
                        <th className="px-4 py-3 font-medium">{t.scanBarcode}</th>
                        <th className="px-4 py-3 font-medium">{t.barcodeMatch}</th>
                        <th className="px-4 py-3 font-medium">{t.inspectionQty}</th>
                        <th className="px-4 py-3 font-medium">{t.judgment}</th>
                        <th className="px-4 py-3 font-medium">{t.ngReason}</th>
                        <th className="px-4 py-3 font-medium">{t.ngHandling}</th>
                        <th className="px-4 py-3 font-medium">{t.ipqcInspector}</th>
                        <th className="px-4 py-3 font-medium">{t.status}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {records.length === 0 ? (
                        <tr>
                          <td colSpan={10} className="px-6 py-12 text-center text-slate-500">
                            {t.noData}
                          </td>
                        </tr>
                      ) : (
                        records.map(r => (
                          <tr key={r.id} className={`hover:bg-slate-50 transition-colors text-sm ${r.isDuplicate ? 'bg-yellow-50/50' : ''}`}>
                            <td className="px-4 py-3 text-slate-500">{r.timestamp}</td>
                            <td className="px-4 py-3 font-medium text-slate-900">{r.modelName}</td>
                            <td className="px-4 py-3 font-mono">
                              <span className={`px-2 py-1 rounded ${r.isDuplicate ? 'bg-yellow-200 text-yellow-800 font-bold' : 'text-slate-600'}`}>
                                {r.scannedBarcode}
                                {r.isDuplicate && <span className="ml-1 text-xs font-normal">({t.duplicate})</span>}
                              </span>
                            </td>
                            <td className="px-4 py-3">
                              {r.isBarcodeMatch ? (
                                <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-emerald-100 text-emerald-800">
                                  {t.ok}
                                </span>
                              ) : (
                                <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-red-100 text-red-800">
                                  {t.ng}
                                </span>
                              )}
                            </td>
                            <td className="px-4 py-3 text-slate-600">{r.inspectionQty}</td>
                            <td className="px-4 py-3">
                              <span className={`inline-flex items-center px-2 py-0.5 rounded text-xs font-medium ${
                                r.judgment === 'OK' ? 'bg-emerald-100 text-emerald-800' : 'bg-red-100 text-red-800'
                              }`}>
                                {r.judgment}
                              </span>
                            </td>
                            <td className="px-4 py-3 text-slate-600 text-xs max-w-[120px] truncate" title={r.ngReason}>{r.ngReason || '-'}</td>
                            <td className="px-4 py-3 text-slate-600 text-xs max-w-[120px] truncate" title={r.ngHandling}>{r.ngHandling || '-'}</td>
                            <td className="px-4 py-3 text-slate-600">{r.ipqcInspector}</td>
                            <td className="px-4 py-3 text-slate-600">
                              {r.status === 'Normal' ? t.statusNormal : r.status === 'Repair' ? t.statusRepair : t.statusRework}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'qcInfo' && (
          <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
            {/* IPQC Inspector */}
            <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
              <div className="p-6 border-b border-slate-200">
                <h2 className="text-lg font-semibold mb-4 flex items-center gap-2">
                  <Settings className="w-5 h-5 text-indigo-500" />
                  {t.ipqcInspector}
                </h2>
                <div className="flex gap-2">
                  <input 
                    type="text" 
                    value={newInspector}
                    onChange={e => setNewInspector(e.target.value)}
                    className="flex-1 px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
                    placeholder={t.name}
                  />
                  <button 
                    onClick={() => {
                      if (newInspector && !inspectors.includes(newInspector)) {
                        setInspectors([...inspectors, newInspector]);
                        setNewInspector('');
                      }
                    }}
                    className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-xl transition-colors flex items-center justify-center"
                  >
                    <Plus className="w-5 h-5" />
                  </button>
                </div>
              </div>
              <div className="p-0">
                <div className="bg-slate-50 px-6 py-2 text-xs font-medium text-slate-500 uppercase tracking-wider border-b border-slate-200">
                  {t.inspectorList}
                </div>
                <ul className="divide-y divide-slate-100 max-h-[400px] overflow-y-auto">
                  {inspectors.length === 0 ? (
                    <li className="px-6 py-4 text-sm text-slate-500 text-center">{t.noData}</li>
                  ) : (
                    inspectors.map((ins, idx) => (
                      <li key={idx} className="px-6 py-3 flex items-center justify-between hover:bg-slate-50">
                        <span className="text-sm font-medium text-slate-700">{ins}</span>
                        <button 
                          onClick={() => setInspectors(inspectors.filter(i => i !== ins))}
                          className="text-red-400 hover:text-red-600 p-1 rounded-lg hover:bg-red-50 transition-colors"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </li>
                    ))
                  )}
                </ul>
              </div>
            </div>

            {/* NG Reason */}
            <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
              <div className="p-6 border-b border-slate-200">
                <h2 className="text-lg font-semibold mb-4 flex items-center gap-2">
                  <XCircle className="w-5 h-5 text-red-500" />
                  {t.ngReason}
                </h2>
                <div className="flex gap-2">
                  <input 
                    type="text" 
                    value={newNgReason}
                    onChange={e => setNewNgReason(e.target.value)}
                    className="flex-1 px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-red-500 focus:border-red-500 outline-none transition-all"
                    placeholder={t.name}
                  />
                  <button 
                    onClick={() => {
                      if (newNgReason && !ngReasons.includes(newNgReason)) {
                        setNgReasons([...ngReasons, newNgReason]);
                        setNewNgReason('');
                      }
                    }}
                    className="bg-red-500 hover:bg-red-600 text-white px-4 py-2 rounded-xl transition-colors flex items-center justify-center"
                  >
                    <Plus className="w-5 h-5" />
                  </button>
                </div>
              </div>
              <div className="p-0">
                <div className="bg-slate-50 px-6 py-2 text-xs font-medium text-slate-500 uppercase tracking-wider border-b border-slate-200">
                  {t.ngReasonList}
                </div>
                <ul className="divide-y divide-slate-100 max-h-[400px] overflow-y-auto">
                  {ngReasons.length === 0 ? (
                    <li className="px-6 py-4 text-sm text-slate-500 text-center">{t.noData}</li>
                  ) : (
                    ngReasons.map((reason, idx) => (
                      <li key={idx} className="px-6 py-3 flex items-center justify-between hover:bg-slate-50">
                        <span className="text-sm font-medium text-slate-700">{reason}</span>
                        <button 
                          onClick={() => setNgReasons(ngReasons.filter(r => r !== reason))}
                          className="text-red-400 hover:text-red-600 p-1 rounded-lg hover:bg-red-50 transition-colors"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </li>
                    ))
                  )}
                </ul>
              </div>
            </div>

            {/* NG Handling */}
            <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
              <div className="p-6 border-b border-slate-200">
                <h2 className="text-lg font-semibold mb-4 flex items-center gap-2">
                  <ClipboardList className="w-5 h-5 text-orange-500" />
                  {t.ngHandling}
                </h2>
                <div className="flex gap-2">
                  <input 
                    type="text" 
                    value={newNgHandling}
                    onChange={e => setNewNgHandling(e.target.value)}
                    className="flex-1 px-4 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-orange-500 focus:border-orange-500 outline-none transition-all"
                    placeholder={t.name}
                  />
                  <button 
                    onClick={() => {
                      if (newNgHandling && !ngHandlings.includes(newNgHandling)) {
                        setNgHandlings([...ngHandlings, newNgHandling]);
                        setNewNgHandling('');
                      }
                    }}
                    className="bg-orange-500 hover:bg-orange-600 text-white px-4 py-2 rounded-xl transition-colors flex items-center justify-center"
                  >
                    <Plus className="w-5 h-5" />
                  </button>
                </div>
              </div>
              <div className="p-0">
                <div className="bg-slate-50 px-6 py-2 text-xs font-medium text-slate-500 uppercase tracking-wider border-b border-slate-200">
                  {t.ngHandlingList}
                </div>
                <ul className="divide-y divide-slate-100 max-h-[400px] overflow-y-auto">
                  {ngHandlings.length === 0 ? (
                    <li className="px-6 py-4 text-sm text-slate-500 text-center">{t.noData}</li>
                  ) : (
                    ngHandlings.map((handling, idx) => (
                      <li key={idx} className="px-6 py-3 flex items-center justify-between hover:bg-slate-50">
                        <span className="text-sm font-medium text-slate-700">{handling}</span>
                        <button 
                          onClick={() => setNgHandlings(ngHandlings.filter(h => h !== handling))}
                          className="text-red-400 hover:text-red-600 p-1 rounded-lg hover:bg-red-50 transition-colors"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </li>
                    ))
                  )}
                </ul>
              </div>
            </div>
          </div>
        )}

      </main>
    </div>
  );
}
