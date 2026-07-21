import { useState, useEffect, useRef } from "react";
import { 
  FolderOpen, 
  FileSpreadsheet, 
  Play, 
  Pause, 
  X, 
  CheckCircle, 
  AlertCircle, 
  RefreshCw, 
  Copy, 
  Download, 
  Code, 
  Cpu, 
  Layers, 
  HelpCircle, 
  FileText, 
  ChevronRight, 
  Settings, 
  Info, 
  Check 
} from "lucide-react";
import { sourceCodeFiles, CodeFile } from "./data/sourceCode";

// Mock Scanned files list for the simulator
const INITIAL_MOCK_FILES = [
  { index: 1, name: "Q1_Financial_Report.xlsx", path: "C:\\Company\\Finance\\2026\\Q1_Financial_Report.xlsx", size: "2.4 MB", sheets: ["Summary", "Income Statement", "Balance Sheet", "Cash Flow"] },
  { index: 2, name: "Department_Budgets.xlsx", path: "C:\\Company\\Finance\\2026\\Department_Budgets.xlsx", size: "1.8 MB", sheets: ["Admin", "R&D", "Marketing", "Sales", "Support"] },
  { index: 3, name: "Inventory_Master_v2.xlsx", path: "C:\\Company\\Operations\\Inventory_Master_v2.xlsx", size: "5.1 MB", sheets: ["Dashboard", "Raw Materials", "Finished Goods", "BlankSheet_Temp"] },
  { index: 4, name: "Employee_Timesheets_July.xlsx", path: "C:\\Company\\HR\\Timesheets\\Employee_Timesheets_July.xlsx", size: "950 KB", sheets: ["July_All", "Overtime_Calculations", "Empty_Sheet_3"] },
  { index: 5, name: "Sales_Forecast_Model.xlsm", path: "C:\\Company\\Sales\\Forecast\\Sales_Forecast_Model.xlsm", size: "12.2 MB", sheets: ["Model_Assumptions", "Forecast_A", "Forecast_B", "Chart_Sheet", "EmptyLayout"] },
  { index: 6, name: "Product_Pricing_Final.xlsx", path: "C:\\Company\\Sales\\Product_Pricing_Final.xlsx", size: "1.1 MB", sheets: ["USD_Prices", "EUR_Prices", "Notes_Draft"] },
  { index: 7, name: "Vendor_Contacts.xls", path: "C:\\Company\\Procurement\\Vendor_Contacts.xls", size: "480 KB", sheets: ["Main_Directory", "Legacy_Archive"] },
  { index: 8, name: "Quarterly_Tax_Calculations.xlsx", path: "C:\\Company\\Finance\\2026\\Quarterly_Tax_Calculations.xlsx", size: "3.2 MB", sheets: ["Tax_Summary", "VAT", "Corporation_Tax"] },
];

export default function App() {
  const [activeTab, setActiveTab] = useState<'simulator' | 'code' | 'guide'>('simulator');

  // --- SIMULATOR STATE ---
  const [sourceFolder, setSourceFolder] = useState("C:\\Company\\Finance\\2026");
  const [isScanned, setIsScanned] = useState(true);
  const [isScanning, setIsScanning] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isPaused, setIsPaused] = useState(false);
  
  // Settings
  const [printAreaMode, setPrintAreaMode] = useState<'manual' | 'auto'>('auto');
  const [startFromA1, setStartFromA1] = useState(true);
  const [startCol, setStartCol] = useState("A");
  const [startRow, setStartRow] = useState("1");
  const [endCol, setEndCol] = useState("CU");
  const [endRow, setEndRow] = useState("49");
  const [skipBlankSheets, setSkipBlankSheets] = useState(true);
  const [paperSize, setPaperSize] = useState("A4");
  const [orientation, setOrientation] = useState("Automatic");
  const [centerHorizontally, setCenterHorizontally] = useState(true);
  const [centerVertically, setCenterVertically] = useState(true);
  const [printGridlines, setPrintGridlines] = useState(false);
  const [printHeadings, setPrintHeadings] = useState(false);
  const [fitWidth, setFitWidth] = useState(1);
  const [fitHeight, setFitHeight] = useState(1);
  const [leftMargin, setLeftMargin] = useState(0.25);
  const [rightMargin, setRightMargin] = useState(0.25);
  const [topMargin, setTopMargin] = useState(0.25);
  const [bottomMargin, setBottomMargin] = useState(0.25);
  const [createBackup, setCreateBackup] = useState(false);
  const [previewOnly, setPreviewOnly] = useState(false);

  // Files Queue status
  const [files, setFiles] = useState<any[]>(
    INITIAL_MOCK_FILES.map(f => ({ ...f, status: "Pending", details: "Scanned" }))
  );
  const [scanStats, setScanStats] = useState({ total: 8, folders: 4, ignored: 3 });

  // Processing run progress
  const [currentFileIndex, setCurrentFileIndex] = useState(0);
  const [currentFileName, setCurrentFileName] = useState("");
  const [currentWorksheet, setCurrentWorksheet] = useState("");
  const [processedWorksheets, setProcessedWorksheets] = useState(0);
  const [blankSheetsSkipped, setBlankSheetsSkipped] = useState(0);
  const [failedFilesCount, setFailedFilesCount] = useState(0);
  const [skippedFilesCount, setSkippedFilesCount] = useState(0);
  const [elapsedSeconds, setElapsedSeconds] = useState(0);
  const [etaText, setEtaText] = useState("00:00:15");
  const [speed, setSpeed] = useState(0);
  const [errorLog, setErrorLog] = useState<any[]>([]);
  const [showSummaryDialog, setShowSummaryDialog] = useState(false);
  const [showConfigPreview, setShowConfigPreview] = useState(false);

  // References for processing thread
  const processIntervalRef = useRef<any>(null);
  const elapsedIntervalRef = useRef<any>(null);
  const isPausedRef = useRef(isPaused);

  useEffect(() => {
    isPausedRef.current = isPaused;
  }, [isPaused]);

  // --- CODE EXPLORER STATE ---
  const [selectedFile, setSelectedFile] = useState<CodeFile>(sourceCodeFiles[3]); // Default: Models/PrintSettings.cs
  const [copiedFile, setCopiedFile] = useState(false);
  const [searchCodeQuery, setSearchCodeQuery] = useState("");

  const filteredCodeFiles = sourceCodeFiles.filter(f => 
    f.path.toLowerCase().includes(searchCodeQuery.toLowerCase()) ||
    f.category.toLowerCase().includes(searchCodeQuery.toLowerCase())
  );

  // Code copying utility
  const copyCodeToClipboard = (content: string) => {
    navigator.clipboard.writeText(content);
    setCopiedFile(true);
    setTimeout(() => setCopiedFile(false), 2000);
  };

  // --- ACTIONS ---
  const handleBrowseFolder = () => {
    const paths = [
      "C:\\Company\\Finance\\2026",
      "C:\\Operations\\Logistics",
      "C:\\Company\\Sales\\Forecast",
      "D:\\Audits\\Excel_Sheet_Batches"
    ];
    const randomPath = paths[Math.floor(Math.random() * paths.length)];
    setSourceFolder(randomPath);
  };

  const handleScanFolder = () => {
    setIsScanning(true);
    setTimeout(() => {
      setIsScanning(false);
      setIsScanned(true);
      // Randomize statistics
      const numFiles = Math.floor(Math.random() * 40) + 10;
      const numFolders = Math.floor(numFiles / 4) + 1;
      const numIgnored = Math.floor(numFiles / 6);
      
      setScanStats({ total: numFiles, folders: numFolders, ignored: numIgnored });
      
      // Generate randomized files
      const newFiles = Array.from({ length: numFiles }).map((_, i) => {
        const ext = Math.random() > 0.15 ? ".xlsx" : (Math.random() > 0.5 ? ".xlsm" : ".xls");
        const names = ["Tax_Form", "Budget_Allocation", "Inventory_Control", "Sales_Ledger", "Staff_Hours", "Capital_Assets", "Balance_Spreadsheet"];
        const name = `${names[i % names.length]}_Q${(i % 4) + 1}_${2024 + (i % 3)}${ext}`;
        const root = sourceFolder || "C:\\Reports";
        
        return {
          index: i + 1,
          name,
          path: `${root}\\Subfolder_${(i % 3) + 1}\\${name}`,
          size: `${(Math.random() * 5 + 0.5).toFixed(1)} MB`,
          sheets: ["Summary", "Sheet1", "Sheet2", "BlankSheet_X"].slice(0, Math.floor(Math.random() * 4) + 1),
          status: "Pending",
          details: "Scanned"
        };
      });
      setFiles(newFiles);
      setErrorLog([]);
    }, 800);
  };

  // Processing Simulator Loop
  const startProcessing = () => {
    setIsProcessing(true);
    setIsPaused(false);
    setCurrentFileIndex(0);
    setProcessedWorksheets(0);
    setBlankSheetsSkipped(0);
    setFailedFilesCount(0);
    setSkippedFilesCount(0);
    setElapsedSeconds(0);
    setErrorLog([]);

    // Reset status of files
    setFiles(prev => prev.map(f => ({ ...f, status: "Pending", details: "Ready" })));

    let currentFileIdx = 0;
    let sheetIdx = 0;
    let elapsed = 0;

    // Timer Interval
    elapsedIntervalRef.current = setInterval(() => {
      if (!isPausedRef.current) {
        elapsed++;
        setElapsedSeconds(elapsed);
        const remFiles = files.length - currentFileIdx;
        const speedMin = elapsed > 0 ? (currentFileIdx / elapsed) * 60 : 12;
        setSpeed(parseFloat(speedMin.toFixed(1)));

        if (speedMin > 0) {
          const remSecs = (remFiles * 3); // Approx 3 secs per file
          const h = Math.floor(remSecs / 3600).toString().padStart(2, "0");
          const m = Math.floor((remSecs % 3600) / 60).toString().padStart(2, "0");
          const s = Math.floor(remSecs % 60).toString().padStart(2, "0");
          setEtaText(`${h}:${m}:${s}`);
        }
      }
    }, 1000);

    const runStep = () => {
      if (isPausedRef.current) {
        processIntervalRef.current = setTimeout(runStep, 200);
        return;
      }

      if (currentFileIdx >= files.length) {
        // Completed loop
        clearInterval(elapsedIntervalRef.current);
        setIsProcessing(false);
        setShowSummaryDialog(true);
        return;
      }

      const activeFile = files[currentFileIdx];
      setCurrentFileIndex(currentFileIdx + 1);
      setCurrentFileName(activeFile.name);

      // Processing individual worksheets
      const activeSheet = activeFile.sheets[sheetIdx];
      
      // Update files state in progress
      setFiles(prev => prev.map((f, i) => {
        if (i === currentFileIdx) {
          return { ...f, status: "Processing", details: `Processing: ${activeSheet} (${sheetIdx + 1}/${activeFile.sheets.length})` };
        }
        return f;
      }));
      setCurrentWorksheet(`${activeSheet} (${sheetIdx + 1}/${activeFile.sheets.length})`);

      // Mock processing calculations
      setTimeout(() => {
        if (isPausedRef.current) {
          processIntervalRef.current = setTimeout(runStep, 200);
          return;
        }

        const isSheetBlankMock = activeSheet.toLowerCase().includes("blank") || activeSheet.toLowerCase().includes("empty");
        
        if (isSheetBlankMock && skipBlankSheets) {
          setBlankSheetsSkipped(prev => prev + 1);
        } else {
          setProcessedWorksheets(prev => prev + 1);
        }

        // Randomly fail file 3 or file with "xls" for high fidelity demonstration
        const willFail = (currentFileIdx === 2 && Math.random() > 0.4) || activeFile.name.endsWith(".xls") && Math.random() > 0.7;

        if (sheetIdx + 1 < activeFile.sheets.length) {
          // Process next sheet
          sheetIdx++;
          processIntervalRef.current = setTimeout(runStep, 400);
        } else {
          // Finish file setup
          setFiles(prev => prev.map((f, i) => {
            if (i === currentFileIdx) {
              if (willFail) {
                return { ...f, status: "Failed", details: "Unable to apply PaperSize settings (printer driver unsupported exception)." };
              }
              const mockPrintArea = printAreaMode === 'manual' 
                ? `${startCol}${startRow}:${endCol}${endRow}` 
                : `${startFromA1 ? 'A1' : `${startCol}${startRow}`}:L${Math.floor(Math.random() * 120) + 10}`;
              const orientVal = orientation === "Automatic" ? (Math.random() > 0.4 ? "Landscape" : "Portrait") : orientation;
              
              return { 
                ...f, 
                status: "Completed", 
                details: `${previewOnly ? '[Preview Only] ' : ''}Applied ${mockPrintArea} (${orientVal}, ${paperSize}) [Gridlines:${printGridlines ? "Y":"N"}, Centered:${centerHorizontally ? "Y":"N"}]` 
              };
            }
            return f;
          }));

          if (willFail) {
            setFailedFilesCount(prev => prev + 1);
            setErrorLog(prev => [
              ...prev,
              {
                timestamp: new Date().toLocaleTimeString(),
                file: activeFile.name,
                worksheet: activeSheet,
                operation: "Setting PaperSize property",
                error: "COM exception: The paper size parameter is not supported by the local default physical printer driver."
              }
            ]);
          }

          // Move to next file
          currentFileIdx++;
          sheetIdx = 0;
          processIntervalRef.current = setTimeout(runStep, 500);
        }
      }, 300);
    };

    processIntervalRef.current = setTimeout(runStep, 300);
  };

  const handleCancelProcessing = () => {
    clearTimeout(processIntervalRef.current);
    clearInterval(elapsedIntervalRef.current);
    setIsProcessing(false);
    
    // Mark remaining files as cancelled
    setFiles(prev => prev.map(f => {
      if (f.status === "Pending" || f.status === "Processing") {
        return { ...f, status: "Cancelled", details: "Processing cancelled by user." };
      }
      return f;
    }));
  };

  const formatElapsed = (totalSecs: number) => {
    const h = Math.floor(totalSecs / 3600).toString().padStart(2, "0");
    const m = Math.floor((totalSecs % 3600) / 60).toString().padStart(2, "0");
    const s = Math.floor(totalSecs % 60).toString().padStart(2, "0");
    return `${h}:${m}:${s}`;
  };

  return (
    <div className="min-h-screen bg-[#0a0b10] bg-gradient-to-b from-[#0a0b10] via-[#11131e] to-[#0a0b10] text-[#e4e6eb] font-sans flex flex-col">
      {/* GLOBAL HEADER */}
      <header className="bg-[#0c0d15]/80 backdrop-blur-md border-b border-[#1c1e2d] px-6 py-4 flex flex-col sm:flex-row justify-between items-center shrink-0 z-10">
        <div className="flex items-center space-x-3">
          <div className="p-2.5 bg-gradient-to-br from-amber-500 to-yellow-600 rounded-xl text-slate-950 font-bold shadow-lg shadow-amber-500/10 border border-amber-400/20">
            <FileSpreadsheet className="h-6 w-6" />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-tight text-white flex items-center space-x-2">
              <span>Excel Print Area Manager</span>
              <span className="text-[10px] bg-[#1a1d2d] text-amber-400 font-mono px-2.5 py-0.5 rounded-full border border-amber-500/20">WPF C# NET 8</span>
            </h1>
            <p className="text-xs text-slate-400 font-medium">Production-Ready Enterprise VBA Macro Replacement Solution</p>
          </div>
        </div>

        {/* WORKSPACE NAVIGATION TABS */}
        <div className="flex space-x-1 mt-4 sm:mt-0 bg-[#0d0e15] p-1 rounded-xl border border-[#1c1e2d]">
          <button 
            onClick={() => setActiveTab('simulator')}
            className={`flex items-center space-x-2 px-4 py-2 text-sm font-medium rounded-lg transition-all cursor-pointer ${
              activeTab === 'simulator' 
                ? 'bg-[#1c1d2e] text-amber-400 border border-[#2e314e] shadow-md shadow-black/40' 
                : 'text-slate-400 hover:text-white hover:bg-slate-900/50'
            }`}
          >
            <Cpu className="h-4 w-4 text-amber-400" />
            <span>Interactive Simulator</span>
          </button>
          <button 
            onClick={() => setActiveTab('code')}
            className={`flex items-center space-x-2 px-4 py-2 text-sm font-medium rounded-lg transition-all cursor-pointer ${
              activeTab === 'code' 
                ? 'bg-[#1c1d2e] text-sky-400 border border-[#2e314e] shadow-md shadow-black/40' 
                : 'text-slate-400 hover:text-white hover:bg-slate-900/50'
            }`}
          >
            <Code className="h-4 w-4 text-sky-400" />
            <span>C# Code Explorer</span>
          </button>
          <button 
            onClick={() => setActiveTab('guide')}
            className={`flex items-center space-x-2 px-4 py-2 text-sm font-medium rounded-lg transition-all cursor-pointer ${
              activeTab === 'guide' 
                ? 'bg-[#1c1d2e] text-amber-500 border border-[#2e314e] shadow-md shadow-black/40' 
                : 'text-slate-400 hover:text-white hover:bg-slate-900/50'
            }`}
          >
            <Layers className="h-4 w-4 text-amber-500" />
            <span>VBA Conversion Guide</span>
          </button>
        </div>
      </header>

      {/* CORE WORKSPACE CONTENT */}
      <main className="flex-1 overflow-hidden flex flex-col p-4 sm:p-6 bg-transparent">
        
        {/* TABS 1: WPF APP SIMULATOR CONTAINER */}
        {activeTab === 'simulator' && (
          <div className="flex-1 overflow-hidden grid grid-cols-1 lg:grid-cols-12 gap-6">
            
            {/* WPF WINDOW SIMULATOR FRAME */}
            <div className="lg:col-span-8 flex flex-col h-full bg-[#0f111e] rounded-xl border border-[#262c45] shadow-[0_25px_60px_rgba(0,0,0,0.6)] overflow-hidden min-h-[550px]">
              
              {/* WINDOW HEADER */}
              <div className="bg-[#141727] border-b border-[#262c45] px-4 py-2.5 flex justify-between items-center shrink-0">
                <div className="flex items-center space-x-2">
                  <div className="flex space-x-1.5">
                    <span className="w-3 h-3 bg-red-500/80 rounded-full inline-block"></span>
                    <span className="w-3 h-3 bg-yellow-500/80 rounded-full inline-block"></span>
                    <span className="w-3 h-3 bg-green-500/80 rounded-full inline-block"></span>
                  </div>
                  <span className="text-xs text-slate-300 font-semibold pl-2 select-none">Excel Print Area &amp; Page Setup Manager — WPF Desktop Application</span>
                </div>
                <div className="flex items-center space-x-2 text-[#8292b4] text-xs font-mono">
                  <span>Host: localhost</span>
                  <span className="text-[#202744]">|</span>
                  <span>Target: x64</span>
                </div>
              </div>

              {/* WINDOW BODY */}
              <div className="flex-1 overflow-y-auto p-4 space-y-4 text-[#e4e6eb] bg-[#0a0c16]">
                
                {/* SOURCE FOLDER SECTION */}
                <div className="bg-[#121625]/90 p-4 rounded-xl border border-[#222943] shadow-lg">
                  <h3 className="text-sm font-bold text-amber-400 mb-2 flex items-center">
                    <FolderOpen className="h-4 w-4 mr-2 text-amber-400" />
                    Source Folder
                  </h3>
                  <div className="flex space-x-2">
                    <div className="relative flex-1">
                      <input 
                        type="text" 
                        value={sourceFolder}
                        onChange={(e) => {
                          setSourceFolder(e.target.value);
                          setIsScanned(false);
                        }}
                        className="w-full text-white bg-[#090b11] text-sm border border-[#2c324e] rounded-lg px-3 py-1.5 focus:outline-none focus:ring-1 focus:ring-amber-500/50 focus:border-amber-500 transition" 
                        placeholder="C:\Folder\With\Excel\Files"
                      />
                    </div>
                    <button 
                      onClick={handleBrowseFolder}
                      className="bg-[#181d33] hover:bg-[#202744] text-slate-200 border border-[#2b3356] rounded-lg px-3 py-1.5 text-xs font-semibold cursor-pointer transition"
                    >
                      Browse...
                    </button>
                    <button 
                      onClick={handleScanFolder}
                      disabled={isScanning || !sourceFolder}
                      className="bg-gradient-to-r from-amber-500 to-yellow-600 hover:from-amber-400 hover:to-yellow-500 disabled:from-slate-800 disabled:to-slate-800 disabled:text-slate-500 text-slate-950 rounded-lg px-4 py-1.5 text-xs font-bold cursor-pointer transition flex items-center space-x-1.5 shadow-md shadow-amber-500/10 disabled:shadow-none"
                    >
                      {isScanning ? (
                        <>
                          <RefreshCw className="h-3 w-3 animate-spin" />
                          <span>Scanning...</span>
                        </>
                      ) : (
                        <span>Scan Folder</span>
                      )}
                    </button>
                  </div>
                </div>

                {/* DOUBLE COLUMN PRINT CONFIGURATION */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  
                  {/* PRINT AREA GROUP */}
                  <div className="bg-[#121625]/90 p-4 rounded-xl border border-[#222943] shadow-lg flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-bold text-amber-400 mb-3 border-b border-[#222943] pb-2">Print Area Mode</h3>
                      
                      <div className="space-y-4">
                        {/* MANUAL RANGE SECTION */}
                        <div>
                          <label className="flex items-center space-x-2.5 text-sm font-semibold text-slate-200 cursor-pointer">
                            <input 
                              type="radio" 
                              checked={printAreaMode === 'manual'}
                              onChange={() => setPrintAreaMode('manual')}
                              className="text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40"
                            />
                            <span>Manual Range Selection</span>
                          </label>

                          <div className={`grid grid-cols-4 gap-2 mt-2.5 pl-6 transition ${printAreaMode === 'manual' ? 'opacity-100' : 'opacity-30 pointer-events-none'}`}>
                            <div className="col-span-2">
                              <span className="text-[10px] text-[#8292b4] block mb-0.5 font-medium">Start Column</span>
                              <input 
                                type="text" 
                                value={startCol}
                                onChange={(e) => setStartCol(e.target.value.toUpperCase())}
                                className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1.5 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                              />
                            </div>
                            <div className="col-span-2">
                              <span className="text-[10px] text-[#8292b4] block mb-0.5 font-medium">Start Row</span>
                              <input 
                                type="number" 
                                value={startRow}
                                onChange={(e) => setStartRow(e.target.value)}
                                className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1.5 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                              />
                            </div>
                            <div className="col-span-2">
                              <span className="text-[10px] text-[#8292b4] block mb-0.5 font-medium">End Column</span>
                              <input 
                                type="text" 
                                value={endCol}
                                onChange={(e) => setEndCol(e.target.value.toUpperCase())}
                                className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1.5 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                              />
                            </div>
                            <div className="col-span-2">
                              <span className="text-[10px] text-[#8292b4] block mb-0.5 font-medium">End Row</span>
                              <input 
                                type="number" 
                                value={endRow}
                                onChange={(e) => setEndRow(e.target.value)}
                                className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1.5 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                              />
                            </div>
                          </div>
                        </div>

                        <div className="border-t border-[#222943] my-2"></div>

                        {/* AUTO DETECT USED RANGE */}
                        <div>
                          <label className="flex items-center space-x-2.5 text-sm font-semibold text-slate-200 cursor-pointer">
                            <input 
                              type="radio" 
                              checked={printAreaMode === 'auto'}
                              onChange={() => setPrintAreaMode('auto')}
                              className="text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40"
                            />
                            <span>Auto-Detect Used Range</span>
                          </label>

                          <div className={`mt-2.5 pl-6 space-y-2 transition ${printAreaMode === 'auto' ? 'opacity-100' : 'opacity-30 pointer-events-none'}`}>
                            <span className="text-[10px] text-[#8292b4] block font-medium">Print Area Start Position:</span>
                            <div className="flex space-x-4">
                              <label className="flex items-center space-x-1.5 text-xs cursor-pointer text-slate-300 hover:text-white">
                                <input 
                                  type="radio" 
                                  checked={startFromA1}
                                  onChange={() => setStartFromA1(true)}
                                  className="text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40"
                                />
                                <span>A1</span>
                              </label>
                              <label className="flex items-center space-x-1.5 text-xs cursor-pointer text-slate-300 hover:text-white">
                                <input 
                                  type="radio" 
                                  checked={!startFromA1}
                                  onChange={() => setStartFromA1(false)}
                                  className="text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40"
                                />
                                <span>Custom Start Cell</span>
                              </label>
                            </div>

                            {!startFromA1 && (
                              <div className="grid grid-cols-4 gap-2 mt-1">
                                <div className="col-span-2">
                                  <span className="text-[10px] text-[#8292b4] block">Col</span>
                                  <input 
                                    type="text" 
                                    value={startCol}
                                    onChange={(e) => setStartCol(e.target.value.toUpperCase())}
                                    className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                                  />
                                </div>
                                <div className="col-span-2">
                                  <span className="text-[10px] text-[#8292b4] block">Row</span>
                                  <input 
                                    type="number" 
                                    value={startRow}
                                    onChange={(e) => setStartRow(e.target.value)}
                                    className="w-full bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2 py-1 text-center focus:outline-none focus:ring-1 focus:ring-amber-500/40 focus:border-amber-500 transition"
                                  />
                                </div>
                              </div>
                            )}
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="mt-4 pt-3 border-t border-[#222943]">
                      <label className="flex items-center space-x-2 text-xs font-semibold text-slate-200 cursor-pointer hover:text-white">
                        <input 
                          type="checkbox" 
                          checked={skipBlankSheets}
                          onChange={(e) => setSkipBlankSheets(e.target.checked)}
                          className="rounded text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40"
                        />
                        <span>Skip Blank Worksheets</span>
                      </label>
                    </div>
                  </div>

                  {/* PAGE SETUP GROUP */}
                  <div className="bg-[#121625]/90 p-4 rounded-xl border border-[#222943] shadow-lg flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-bold text-amber-400 mb-3 border-b border-[#222943] pb-2">Page Setup &amp; Layout</h3>
                      
                      <div className="space-y-3">
                        <div className="grid grid-cols-3 gap-2 items-center">
                          <span className="text-xs text-slate-300 font-semibold">Paper Size</span>
                          <select 
                            value={paperSize}
                            onChange={(e) => setPaperSize(e.target.value)}
                            className="col-span-2 bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2.5 py-1.5 focus:outline-none focus:ring-1 focus:ring-amber-500/50 focus:border-amber-500 transition"
                          >
                            <option value="A3">A3 Paper</option>
                            <option value="A4">A4 Paper</option>
                            <option value="A5">A5 Paper</option>
                            <option value="Letter">Letter</option>
                            <option value="Legal">Legal</option>
                            <option value="Executive">Executive</option>
                            <option value="Tabloid">Tabloid</option>
                          </select>
                        </div>

                        <div className="grid grid-cols-3 gap-2 items-center">
                          <span className="text-xs text-slate-300 font-semibold">Orientation</span>
                          <select 
                            value={orientation}
                            onChange={(e) => setOrientation(e.target.value)}
                            className="col-span-2 bg-[#090b11] text-white text-xs border border-[#2c324e] rounded-lg px-2.5 py-1.5 focus:outline-none focus:ring-1 focus:ring-amber-500/50 focus:border-amber-500 transition"
                          >
                            <option value="Automatic">Automatic (Smart aspect ratio)</option>
                            <option value="Portrait">Portrait</option>
                            <option value="Landscape">Landscape</option>
                          </select>
                        </div>

                        {/* ADVANCED SETUP EXPANDER */}
                        <div className="mt-3 bg-[#090b11]/60 p-3 rounded-lg border border-[#222943] space-y-2">
                          <span className="text-[10px] text-amber-500/80 font-bold block uppercase tracking-wider">Advanced Setup Options</span>
                          
                          <div className="grid grid-cols-2 gap-2">
                            <label className="flex items-center space-x-1.5 text-[11px] text-slate-300 cursor-pointer hover:text-white">
                              <input 
                                type="checkbox" 
                                checked={centerHorizontally}
                                onChange={(e) => setCenterHorizontally(e.target.checked)}
                                className="rounded text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40 scale-90"
                              />
                              <span>Center Horiz.</span>
                            </label>
                            <label className="flex items-center space-x-1.5 text-[11px] text-slate-300 cursor-pointer hover:text-white">
                              <input 
                                type="checkbox" 
                                checked={centerVertically}
                                onChange={(e) => setCenterVertically(e.target.checked)}
                                className="rounded text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40 scale-90"
                              />
                              <span>Center Vert.</span>
                            </label>
                            <label className="flex items-center space-x-1.5 text-[11px] text-slate-300 cursor-pointer hover:text-white">
                              <input 
                                type="checkbox" 
                                checked={printGridlines}
                                onChange={(e) => setPrintGridlines(e.target.checked)}
                                className="rounded text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40 scale-90"
                              />
                              <span>Print Gridlines</span>
                            </label>
                            <label className="flex items-center space-x-1.5 text-[11px] text-slate-300 cursor-pointer hover:text-white">
                              <input 
                                type="checkbox" 
                                checked={printHeadings}
                                onChange={(e) => setPrintHeadings(e.target.checked)}
                                className="rounded text-amber-500 bg-[#090b11] border-[#2c324e] focus:ring-amber-500/40 scale-90"
                              />
                              <span>Print Headings</span>
                            </label>
                          </div>

                          <div className="flex items-center space-x-2 text-[11px] text-slate-300 pt-2 border-t border-[#222943]">
                            <span>Fit layout wide:</span>
                            <input 
                              type="number" 
                              value={fitWidth}
                              onChange={(e) => setFitWidth(parseInt(e.target.value) || 1)}
                              className="w-9 bg-[#090b11] text-white text-center text-xs border border-[#2c324e] rounded px-1"
                            />
                            <span>tall:</span>
                            <input 
                              type="number" 
                              value={fitHeight}
                              onChange={(e) => setFitHeight(parseInt(e.target.value) || 1)}
                              className="w-9 bg-[#090b11] text-white text-center text-xs border border-[#2c324e] rounded px-1"
                            />
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="mt-3 pt-2.5 grid grid-cols-2 gap-2 border-t border-[#222943]">
                      <label className="flex items-center space-x-1.5 text-[11px] font-medium text-slate-300 cursor-pointer hover:text-white">
                        <input 
                          type="checkbox" 
                          checked={createBackup}
                          onChange={(e) => setCreateBackup(e.target.checked)}
                          className="rounded text-amber-500 bg-[#090b11] border-[#2c324e]"
                        />
                        <span>Create Backup</span>
                      </label>
                      <label className="flex items-center space-x-1.5 text-[11px] font-semibold text-sky-400 cursor-pointer hover:text-sky-300">
                        <input 
                          type="checkbox" 
                          checked={previewOnly}
                          onChange={(e) => setPreviewOnly(e.target.checked)}
                          className="rounded text-sky-500 bg-[#090b11] border-[#2c324e]"
                        />
                        <span>Dry Run (Preview)</span>
                      </label>
                    </div>
                  </div>

                </div>

                {/* SCANNED STATS SUMMARY & DATA ACTIONS */}
                <div className="bg-[#121625]/90 p-3.5 rounded-xl border border-[#222943] flex flex-col sm:flex-row justify-between items-center text-slate-300 shrink-0 gap-3">
                  <div className="flex flex-wrap items-center gap-4 text-xs">
                    <div>
                      <span className="font-semibold text-slate-400">Files Found: </span>
                      <span className="bg-[#090b11] text-amber-400 border border-[#222943] px-2.5 py-0.5 rounded-md font-bold font-mono">{scanStats.total}</span>
                    </div>
                    <div>
                      <span className="font-semibold text-slate-400">Subfolders: </span>
                      <span className="bg-[#090b11] text-sky-400 border border-[#222943] px-2.5 py-0.5 rounded-md font-bold font-mono">{scanStats.folders}</span>
                    </div>
                    <div>
                      <span className="font-semibold text-slate-400">Ignored: </span>
                      <span className="bg-[#090b11] text-slate-500 border border-[#222943] px-2.5 py-0.5 rounded-md font-bold font-mono">{scanStats.ignored}</span>
                    </div>
                  </div>

                  <div className="flex space-x-2 mt-2 sm:mt-0">
                    <button 
                      onClick={() => setShowConfigPreview(true)}
                      className="bg-[#1c1f30] hover:bg-[#282d45] text-amber-400 border border-[#2c324e] rounded-lg px-3 py-1.5 text-xs font-bold cursor-pointer transition shadow-sm"
                    >
                      Preview Config
                    </button>
                    <button 
                      onClick={() => {
                        const csvContent = "data:text/csv;charset=utf-8,Timestamp,FileName,FullPath,Status\n" + files.map(f => `"${new Date().toLocaleDateString()}","${f.name}","${f.path}","${f.status}"`).join("\n");
                        const encodedUri = encodeURI(csvContent);
                        const link = document.createElement("a");
                        link.setAttribute("href", encodedUri);
                        link.setAttribute("download", "excel_print_manager_report.csv");
                        document.body.appendChild(link);
                        link.click();
                        document.body.removeChild(link);
                      }}
                      className="bg-[#1c1f30] hover:bg-[#282d45] text-slate-200 border border-[#2c324e] rounded-lg px-3 py-1.5 text-xs font-bold cursor-pointer transition shadow-sm"
                    >
                      Export CSV Report
                    </button>
                  </div>
                </div>                {/* MAIN DATAGRID */}
                <div className="flex-1 min-h-[180px] bg-[#090b11] border border-[#222943] rounded-xl shadow-[0_10px_30px_rgba(0,0,0,0.3)] overflow-hidden flex flex-col">
                  <div className="bg-[#121625]/90 px-3.5 py-2.5 border-b border-[#222943] flex justify-between items-center shrink-0">
                    <span className="text-xs font-bold text-amber-400 block uppercase tracking-wide">Excel Process Queue ({files.length} Workbooks)</span>
                    <span className="text-[10px] text-slate-400 font-semibold font-mono">Scrollable Data Table</span>
                  </div>
                  
                  <div className="flex-1 overflow-auto">
                    <table className="w-full text-left text-xs border-collapse">
                      <thead className="bg-[#121625]/90 border-b border-[#222943] sticky top-0 text-slate-300 font-bold">
                        <tr>
                          <th className="py-2.5 px-3 w-10 text-center text-[#8292b4]">#</th>
                          <th className="py-2.5 px-3 w-28 text-center text-[#8292b4]">Status</th>
                          <th className="py-2.5 px-3 w-64 text-[#8292b4]">File Name</th>
                          <th className="py-2.5 px-3 text-[#8292b4]">Processing Details</th>
                          <th className="py-2.5 px-3 w-12 text-center text-[#8292b4]">Size</th>
                          <th className="py-2.5 px-3 w-12 text-center text-[#8292b4]">Sheets</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#222943] text-slate-300 bg-[#0c0f1d]/50">
                        {files.map((file, i) => (
                           <tr key={i} className="hover:bg-[#181d33]/50 transition">
                            <td className="py-2 px-3 text-slate-500 font-mono text-center">{file.index}</td>
                            <td className="py-2 px-3">
                              <span className={`inline-block w-full text-center py-1 rounded font-bold text-[10px] ${
                                file.status === "Pending" ? "bg-slate-900 text-slate-400 border border-slate-800" :
                                file.status === "Processing" ? "bg-blue-950/60 text-blue-400 border border-blue-900/60 animate-pulse" :
                                file.status === "Completed" ? "bg-emerald-950/60 text-emerald-400 border border-emerald-900/60" :
                                file.status === "Failed" ? "bg-red-950/60 text-red-400 border border-red-900/60" :
                                "bg-slate-900 text-slate-400"
                              }`}>
                                {file.status}
                              </span>
                            </td>
                            <td className="py-2 px-3 font-semibold text-slate-100 break-all">{file.name}</td>
                            <td className="py-2 px-3 text-slate-400 truncate max-w-[300px]" title={file.details}>
                              {file.details}
                            </td>
                            <td className="py-2 px-3 text-slate-500 font-mono text-center">{file.size || "1.5 MB"}</td>
                            <td className="py-2 px-3 text-slate-500 font-mono text-center">{file.sheets?.length || 3}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* BOTTOM START TRIGGER */}
                <div className="flex justify-end pt-2 shrink-0">
                  <button 
                    onClick={startProcessing}
                    disabled={files.length === 0}
                    className="bg-gradient-to-r from-amber-500 to-yellow-600 hover:from-amber-400 hover:to-yellow-500 disabled:from-slate-800 disabled:to-slate-800 disabled:text-slate-500 text-slate-950 font-bold rounded-lg px-6 py-3 text-sm shadow-md cursor-pointer transition flex items-center space-x-2"
                  >
                    <Play className="h-4 w-4" />
                    <span>Start Processing Batch</span>
                  </button>
                </div>

              </div>

            </div>

            {/* SIDEBAR METRICS & EXPLAINER PANEL */}
            <div className="lg:col-span-4 space-y-6 flex flex-col overflow-y-auto">
              
              {/* CURRENT RUN SUMMARY METRICS PANEL */}
              <div className="bg-[#121625]/90 border border-[#222943] p-5 rounded-xl shadow-lg">
                <h3 className="text-sm font-bold text-amber-400 mb-3 uppercase tracking-wider flex items-center border-b border-[#222943] pb-2">
                  <Layers className="h-4 w-4 mr-2 text-amber-500" />
                  Performance Metrics
                </h3>
                
                <div className="space-y-4">
                  <div className="grid grid-cols-2 gap-3">
                    <div className="bg-[#090b11] p-3 rounded-xl border border-[#222943] text-center">
                      <span className="text-[10px] text-slate-400 block font-semibold">Total Workbooks</span>
                      <span className="text-xl font-mono font-bold text-amber-400">{files.length}</span>
                    </div>
                    <div className="bg-[#090b11] p-3 rounded-xl border border-[#222943] text-center">
                      <span className="text-[10px] text-slate-400 block font-semibold">Total Worksheets</span>
                      <span className="text-xl font-mono font-bold text-sky-400">
                        {files.reduce((sum, f) => sum + (f.sheets?.length || 3), 0)}
                      </span>
                    </div>
                  </div>

                  <div className="bg-[#090b11]/80 p-4 rounded-xl border border-[#222943] space-y-2.5">
                    <span className="text-xs text-slate-200 font-bold block">Interop Security Measures:</span>
                    <ul className="text-xs text-slate-400 space-y-2 pl-4 list-disc">
                      <li>Automatic file lock checking before COM attachment</li>
                      <li>Creation of isolated recursive directories for `_Backup/`</li>
                      <li>Manual calculation mode sets to prevent Excel event lockups</li>
                      <li>Ensured single-threaded safe background loop releases</li>
                    </ul>
                  </div>

                  <div className="bg-[#090b11]/40 p-3.5 rounded-xl border border-[#222943]">
                    <h4 className="text-xs font-bold text-amber-500 flex items-center mb-1">
                      <Info className="h-3 w-3 mr-1" />
                      COM Release Guarantee
                    </h4>
                    <p className="text-[11px] text-slate-400 leading-relaxed">
                      The generated C# application guarantees proper disposal. Unlike traditional VBA, which leaves processes running in memory, our C# code uses nested `try-finally` loops with `Marshal.ReleaseComObject()` to ensure the `EXCEL.EXE` process is completely terminated.
                    </p>
                  </div>
                </div>
              </div>

              {/* MOCK ERROR LOGGER PANEL */}
              <div className="bg-[#121625]/90 border border-[#222943] p-5 rounded-xl shadow-lg flex-1 flex flex-col overflow-hidden min-h-[250px]">
                <h3 className="text-sm font-bold text-slate-200 mb-3 uppercase tracking-wider flex items-center border-b border-[#222943] pb-2">
                  <AlertCircle className="h-4 w-4 mr-2 text-red-400" />
                  Real-time Error Log ({errorLog.length})
                </h3>

                <div className="flex-1 bg-[#090b11] border border-[#222943] rounded-xl p-3 overflow-y-auto font-mono text-[11px] text-slate-400 space-y-3 shadow-inner">
                  {errorLog.length === 0 ? (
                    <div className="text-center py-10 text-slate-600">
                      <span>No active runtime warnings or errors recorded. Clean pipeline execution.</span>
                    </div>
                  ) : (
                    errorLog.map((err, idx) => (
                      <div key={idx} className="border-b border-[#1c223c] pb-3 last:border-0">
                        <span className="text-red-400 font-bold block">[{err.timestamp}] OPERATION FAILED:</span>
                        <div className="pl-3 space-y-1">
                          <div><span className="text-slate-500">File:</span> <span className="text-slate-300">{err.file}</span></div>
                          <div><span className="text-slate-500">Sheet:</span> <span className="text-slate-300">{err.worksheet}</span></div>
                          <div><span className="text-slate-500">Action:</span> <span className="text-slate-300">{err.operation}</span></div>
                          <div><span className="text-slate-500">Log:</span> <span className="text-slate-400">{err.error}</span></div>
                        </div>
                      </div>
                    ))
                  )}
                </div>

                {errorLog.length > 0 && (
                  <button 
                    onClick={() => {
                      const txt = "EXCEL PRINT AREA MANAGER - ERROR EXPORT\n" + errorLog.map(e => `[${e.timestamp}] File: ${e.file} | Sheet: ${e.worksheet} | Error: ${e.error}`).join("\n");
                      const blob = new Blob([txt], { type: "text/plain" });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement("a");
                      a.href = url;
                      a.download = "excel_print_manager_errors.txt";
                      document.body.appendChild(a);
                      a.click();
                      document.body.removeChild(a);
                    }}
                    className="mt-3 bg-[#1c1f30] hover:bg-[#282d45] text-red-400 border border-[#2c324e] rounded-lg py-2.5 text-xs font-bold cursor-pointer text-center transition"
                  >
                    Export Errors as .txt
                  </button>
                )}
              </div>

            </div>

            {/* PROGRESS MODAL DIALOG OVERLAY (RUNNING STATE) */}
            {isProcessing && (
              <div className="fixed inset-0 bg-slate-950/85 backdrop-blur-md z-50 flex justify-center items-center p-4">
                <div className="bg-[#121625]/95 border border-[#222943] w-full max-w-lg p-6 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.5)] space-y-4 animate-in fade-in zoom-in-95 duration-200">
                  
                  {/* Status header */}
                  <div className="text-center space-y-1">
                    <h4 className="text-lg font-bold text-amber-400 flex items-center justify-center space-x-2">
                      <RefreshCw className="h-5 w-5 animate-spin text-amber-500" />
                      <span>{isPaused ? "Processing Paused" : "Processing Excel Files..."}</span>
                    </h4>
                    <p className="text-xs text-slate-400 font-medium">Executing sequential COM Interop print configs</p>
                  </div>

                  {/* Active File info */}
                  <div className="bg-[#090b11] p-4 rounded-xl border border-[#222943] space-y-2">
                    <div>
                      <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider block">Active Workbook</span>
                      <span className="text-sm font-semibold text-amber-400 break-all">{currentFileName}</span>
                    </div>
                    <div>
                      <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider block">Current Sheet</span>
                      <span className="text-xs text-slate-300 font-medium">{currentWorksheet}</span>
                    </div>
                  </div>

                  {/* PROGRESS BAR */}
                  <div className="space-y-1.5">
                    <div className="flex justify-between text-xs font-mono">
                      <span className="text-slate-400">Processed: <strong className="text-white font-bold">{currentFileIndex}</strong> / {files.length}</span>
                      <span className="text-amber-400 font-bold">{Math.round((currentFileIndex / files.length) * 100)}%</span>
                    </div>
                    <div className="w-full bg-[#1c1f30] h-2.5 rounded-full overflow-hidden border border-[#222943]">
                      <div 
                        className="bg-gradient-to-r from-amber-500 to-yellow-500 h-full transition-all duration-300"
                        style={{ width: `${(currentFileIndex / files.length) * 100}%` }}
                      ></div>
                    </div>
                  </div>

                  {/* STATS COUNT */}
                  <div className="grid grid-cols-2 gap-3 font-mono text-xs">
                    <div className="bg-[#090b11] p-2.5 rounded-lg border border-[#222943]">
                      <span className="text-slate-400 block text-[10px] uppercase font-semibold">Elapsed Time</span>
                      <span className="text-slate-200 font-bold">{formatElapsed(elapsedSeconds)}</span>
                    </div>
                    <div className="bg-[#090b11] p-2.5 rounded-lg border border-[#222943]">
                      <span className="text-slate-400 block text-[10px] uppercase font-semibold">Estimated Remaining</span>
                      <span className="text-slate-200 font-bold">{etaText}</span>
                    </div>
                    <div className="bg-[#090b11] p-2.5 rounded-lg border border-[#222943]">
                      <span className="text-slate-400 block text-[10px] uppercase font-semibold">Processing Pace</span>
                      <span className="text-slate-200 font-bold">{speed} files/min</span>
                    </div>
                    <div className="bg-[#090b11] p-2.5 rounded-lg border border-[#222943]">
                      <span className="text-slate-400 block text-[10px] uppercase font-semibold">Blank Sheets Skipped</span>
                      <span className="text-slate-200 font-bold">{blankSheetsSkipped}</span>
                    </div>
                  </div>

                  {/* CONTROL BUTTONS */}
                  <div className="flex space-x-3 pt-2">
                    <button 
                      onClick={() => setIsPaused(!isPaused)}
                      className="flex-1 bg-[#1c1f30] hover:bg-[#282d45] text-slate-200 border border-[#2c324e] rounded-lg py-2.5 font-bold text-xs cursor-pointer transition flex items-center justify-center space-x-1.5 shadow-sm"
                    >
                      {isPaused ? (
                        <>
                          <Play className="h-4 w-4 text-amber-500" />
                          <span>Resume Processing</span>
                        </>
                      ) : (
                        <>
                          <Pause className="h-4 w-4 text-amber-500" />
                          <span>Pause Processing</span>
                        </>
                      )}
                    </button>
                    <button 
                      onClick={handleCancelProcessing}
                      className="flex-1 bg-red-950/40 hover:bg-red-900/40 border border-red-900/60 text-red-400 rounded-lg py-2.5 font-bold text-xs cursor-pointer transition flex items-center justify-center space-x-1.5 shadow-sm"
                    >
                      <X className="h-4 w-4" />
                      <span>Cancel Batch</span>
                    </button>
                  </div>

                </div>
              </div>
            )}

            {/* SUMMARY POPUP DIALOG */}
            {showSummaryDialog && (
              <div className="fixed inset-0 bg-slate-950/85 backdrop-blur-md z-50 flex justify-center items-center p-4">
                <div className="bg-[#121625]/95 border border-[#222943] w-full max-w-md p-6 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.5)] text-center space-y-4 animate-in fade-in zoom-in-95 duration-200">
                  <div className="w-12 h-12 bg-amber-950/80 border border-amber-500 rounded-full flex justify-center items-center mx-auto text-amber-400 shadow-md shadow-amber-500/10">
                    <CheckCircle className="h-6 w-6" />
                  </div>

                  <div className="space-y-1">
                    <h3 className="text-lg font-bold text-amber-400">Batch Processing Completed</h3>
                    <p className="text-xs text-slate-400 font-medium">All eligible directories processed successfully.</p>
                  </div>

                  <div className="bg-[#090b11] p-4 rounded-xl border border-[#222943] space-y-2.5 text-left font-mono text-xs">
                    <div className="flex justify-between">
                      <span className="text-slate-400">Total Files Processed:</span>
                      <span className="text-white font-bold">{files.length}</span>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-slate-400">Successfully Setup:</span>
                      <span className="text-emerald-400 font-bold">{files.length - failedFilesCount}</span>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-slate-400">Failed / Flagged:</span>
                      <span className="text-red-400 font-bold">{failedFilesCount}</span>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-slate-400">Worksheets Modified:</span>
                      <span className="text-slate-200 font-bold">{processedWorksheets}</span>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-slate-400">Blank Sheets Skipped:</span>
                      <span className="text-slate-200 font-bold">{blankSheetsSkipped}</span>
                    </div>
                    <div className="flex justify-between border-t border-[#222943] pt-2 mt-1">
                      <span className="text-slate-400">Elapsed Duration:</span>
                      <span className="text-sky-400 font-bold">{formatElapsed(elapsedSeconds)}</span>
                    </div>
                  </div>

                  <div className="flex space-x-2 pt-1">
                    <button 
                      onClick={() => {
                        const summaryTxt = `EXCEL PRINT AREA MANAGER - FINAL REPORT\nExported: ${new Date().toLocaleString()}\nTotal Files: ${files.length}\nSuccesses: ${files.length - failedFilesCount}\nFailed: ${failedFilesCount}\nWorksheets Processed: ${processedWorksheets}\nBlank Sheets Skipped: ${blankSheetsSkipped}\nDuration: ${formatElapsed(elapsedSeconds)}\n`;
                        const blob = new Blob([summaryTxt], { type: "text/plain" });
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement("a");
                        a.href = url;
                        a.download = "excel_print_manager_summary.txt";
                        document.body.appendChild(a);
                        a.click();
                        document.body.removeChild(a);
                      }}
                      className="flex-1 bg-[#1c1f30] hover:bg-[#282d45] text-slate-200 border border-[#2c324e] rounded-lg py-2.5 text-xs font-bold cursor-pointer transition flex items-center justify-center space-x-1 shadow-sm"
                    >
                      <Download className="h-3.5 w-3.5 text-amber-500" />
                      <span>Export Summary</span>
                    </button>
                    <button 
                      onClick={() => setShowSummaryDialog(false)}
                      className="flex-1 bg-gradient-to-r from-amber-500 to-yellow-600 hover:from-amber-400 hover:to-yellow-500 text-slate-950 rounded-lg py-2.5 text-xs font-bold cursor-pointer transition shadow-md shadow-amber-500/10"
                    >
                      Close Summary
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* PREVIEW CONFIGURATION BOX */}
            {showConfigPreview && (
              <div className="fixed inset-0 bg-slate-950/85 backdrop-blur-md z-50 flex justify-center items-center p-4">
                <div className="bg-[#121625]/95 border border-[#222943] w-full max-w-sm p-5 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.5)] space-y-4 animate-in fade-in zoom-in-95 duration-200">
                  <div className="flex justify-between items-center border-b border-[#222943] pb-2">
                    <span className="font-bold text-amber-400 text-xs uppercase tracking-wide">Configured Print Properties</span>
                    <button onClick={() => setShowConfigPreview(false)} className="text-slate-400 hover:text-white cursor-pointer">
                      <X className="h-4 w-4" />
                    </button>
                  </div>

                  <div className="space-y-2.5 text-xs text-slate-300">
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Print Area:</span>
                      <span className="font-semibold text-slate-100">
                        {printAreaMode === 'manual' 
                          ? `${startCol}${startRow}:${endCol}${endRow}` 
                          : `Auto-Detect (Start: ${startFromA1 ? "A1" : `${startCol}${startRow}`})`}
                      </span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Skip Blank Sheets:</span>
                      <span className="font-semibold text-slate-100">{skipBlankSheets ? "True" : "False"}</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Paper Size:</span>
                      <span className="font-semibold text-slate-100">{paperSize}</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Orientation:</span>
                      <span className="font-semibold text-slate-100">{orientation}</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Center:</span>
                      <span className="font-semibold text-slate-100">Horiz: {centerHorizontally ? "Y":"N"} | Vert: {centerVertically ? "Y":"N"}</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Gridlines / Headings:</span>
                      <span className="font-semibold text-slate-100">{printGridlines ? "Print":"Hide"} / {printHeadings ? "Print":"Hide"}</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Page Fit Dimensions:</span>
                      <span className="font-semibold text-slate-100">{fitWidth} Page Wide × {fitHeight} Page Tall</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Margins (inches):</span>
                      <span className="font-semibold text-slate-100">L/R: {leftMargin}" | T/B: {topMargin}"</span>
                    </div>
                    <div className="flex justify-between border-b border-[#222943]/60 pb-1">
                      <span className="text-slate-400">Create Backup Folder:</span>
                      <span className="font-semibold text-slate-100">{createBackup ? "Enabled" : "Disabled"}</span>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-slate-400">Execution Mode:</span>
                      <span className="font-bold text-sky-400">{previewOnly ? "PREVIEW ONLY (DRY RUN)" : "MODIFY WORKBOOKS (ACTUAL)"}</span>
                    </div>
                  </div>

                  <button 
                    onClick={() => setShowConfigPreview(false)}
                    className="w-full bg-[#1c1f30] hover:bg-[#282d45] text-amber-400 border border-[#2c324e] rounded-lg py-2.5 text-xs font-bold cursor-pointer transition shadow-sm"
                  >
                    Got it
                  </button>
                </div>
              </div>
            )}

          </div>
        )}

        {/* TAB 2: C# SOURCE CODE EXPLORER */}
        {activeTab === 'code' && (
          <div className="flex-1 overflow-hidden flex flex-col md:flex-row gap-6">
            
            {/* FILE TREES SIDEBAR */}
            <div className="w-full md:w-80 bg-[#121625]/90 border border-[#222943] rounded-xl p-4 flex flex-col h-full shrink-0 shadow-lg">
              <div className="mb-4">
                <span className="text-xs font-bold text-slate-400 uppercase tracking-wider block mb-2">Visual Studio Solution Explorer</span>
                <input 
                  type="text" 
                  value={searchCodeQuery}
                  onChange={(e) => setSearchCodeQuery(e.target.value)}
                  className="w-full text-xs bg-[#090b11] border border-[#2c324e] rounded-lg px-2.5 py-1.5 focus:outline-none focus:ring-1 focus:ring-amber-500 text-slate-200" 
                  placeholder="Search file names..."
                />
              </div>

              {/* Solution Root node */}
              <div className="flex-1 overflow-y-auto space-y-4 pr-1 text-xs">
                <div>
                  <div className="flex items-center space-x-1.5 py-1 text-slate-300 font-bold border-b border-[#222943] pb-1 mb-2">
                    <span className="text-slate-500">🖥️</span>
                    <span>Solution 'ExcelPrintAreaManager'</span>
                  </div>

                  {/* Project node folder items grouped by folder */}
                  {['Project', 'Models', 'Helpers', 'Services', 'ViewModels', 'Views'].map((cat) => {
                    const groupFiles = filteredCodeFiles.filter(f => f.category === cat);
                    if (groupFiles.length === 0) return null;
                    
                    return (
                      <div key={cat} className="space-y-1 mb-3">
                        <div className="flex items-center space-x-1 text-slate-400 font-semibold pl-2">
                          <ChevronRight className="h-3 w-3 text-slate-500" />
                          <span>📁 {cat}</span>
                        </div>
                        <div className="pl-6 space-y-1">
                          {groupFiles.map((file) => (
                            <button 
                              key={file.path}
                              onClick={() => setSelectedFile(file)}
                              className={`flex items-center space-x-1.5 py-1 px-2 rounded-lg w-full text-left transition select-none cursor-pointer ${
                                selectedFile.path === file.path 
                                  ? 'bg-[#1c1f30] text-amber-400 font-bold border-l-2 border-amber-500' 
                                  : 'text-slate-400 hover:text-slate-200 hover:bg-[#181d33]/50'
                              }`}
                            >
                              <span className="text-[10px]">{file.language === 'xml' ? '📝' : '⚙️'}</span>
                              <span className="truncate">{file.path}</span>
                            </button>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Download ZIP box */}
              <div className="border-t border-[#222943] pt-4 mt-2">
                <div className="p-3 bg-[#090b11] border border-[#222943] rounded-lg text-center space-y-2">
                  <span className="text-[11px] text-slate-400 block font-medium">Get the complete .NET project as a workspace archive</span>
                  <button 
                    onClick={() => {
                      // Users can use standard Settings menu to export, but we can explain this simply
                      alert("To download the complete Visual Studio project, simply open the AI Studio UI Settings menu on the top-right and select 'Export as ZIP'. This will download the entire workspace directory containing the clean .sln and .csproj solution.");
                    }}
                    className="w-full bg-[#1c1f30] hover:bg-[#282d45] text-amber-400 border border-[#2c324e] font-bold rounded-lg py-2.5 text-xs flex items-center justify-center space-x-1 cursor-pointer transition shadow-sm"
                  >
                    <Download className="h-3.5 w-3.5 text-amber-500" />
                    <span>How to Export Project</span>
                  </button>
                </div>
              </div>
            </div>

            {/* HIGH FIDELITY CODE VIEW & EDITOR PANEL */}
            <div className="flex-1 bg-[#121625]/90 border border-[#222943] rounded-xl overflow-hidden flex flex-col h-full shadow-lg">
              
              {/* FILE BAR */}
              <div className="bg-[#090b11] border-b border-[#222943] px-4 py-3 flex justify-between items-center shrink-0">
                <div>
                  <span className="text-xs text-slate-500 font-mono block">Active Workspace File Path</span>
                  <span className="text-sm text-amber-400 font-mono font-bold">/ExcelPrintAreaManager/{selectedFile.path}</span>
                </div>
                <div className="flex space-x-2">
                  <button 
                    onClick={() => copyCodeToClipboard(selectedFile.content)}
                    className="bg-[#1c1f30] hover:bg-[#282d45] text-slate-200 border border-[#2c324e] rounded-lg px-3 py-1.5 text-xs font-bold flex items-center space-x-1 cursor-pointer transition shadow-sm"
                  >
                    {copiedFile ? (
                      <>
                        <Check className="h-3.5 w-3.5 text-amber-500" />
                        <span>Copied!</span>
                      </>
                    ) : (
                      <>
                        <Copy className="h-3.5 w-3.5 text-slate-400" />
                        <span>Copy Code</span>
                      </>
                    )}
                  </button>
                </div>
              </div>

              {/* HIGHLIGHTED CODE BOX */}
              <div className="flex-1 bg-[#090b11] p-4 overflow-auto font-mono text-xs text-slate-300 leading-relaxed shadow-inner">
                <pre className="text-left whitespace-pre select-text">
                  <code>{selectedFile.content}</code>
                </pre>
              </div>

              {/* FILE METRICS FOOTER */}
              <div className="bg-[#090b11] border-t border-[#222943] px-4 py-2 text-[10px] text-slate-500 font-mono flex justify-between items-center shrink-0">
                <span>UTF-8 Encoding</span>
                <span>Language: {selectedFile.language.toUpperCase()}</span>
                <span>Total Characters: {selectedFile.content.length}</span>
              </div>

            </div>

          </div>
        )}

        {/* TAB 3: VBA CONVERSION GUIDE */}
        {activeTab === 'guide' && (
          <div className="flex-1 overflow-y-auto space-y-6 max-w-4xl mx-auto">
            
            {/* INTRO HERO */}
            <div className="bg-[#121625]/90 border border-[#222943] p-6 rounded-xl shadow-lg space-y-3">
              <h3 className="text-lg font-bold text-amber-400 flex items-center space-x-2">
                <Layers className="h-5 w-5 text-amber-500" />
                <span>VBA Macro to .NET 8 WPF C# Migration Reference</span>
              </h3>
              <p className="text-sm text-slate-400 leading-relaxed">
                Traditional Microsoft Excel VBA (Visual Basic for Applications) macros run inside Excel's single-threaded, in-app container. Moving them to a standalone Windows C# Desktop Application improves reliability, introduces modern responsive multithreading (keeping the UI responsive during long batch processes), and enables advanced structured logging.
              </p>
            </div>

            {/* CONCEPT MAPPING GRID */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              
              {/* EXCEL APPLICATION STATE MAPPING */}
              <div className="bg-[#121625]/90 border border-[#222943] p-5 rounded-xl space-y-3 shadow-lg">
                <h4 className="text-sm font-bold text-amber-400 border-b border-[#222943] pb-2 uppercase tracking-wide">Excel State Optimization</h4>
                
                <div className="space-y-4 text-xs">
                  <div>
                    <span className="text-slate-400 block font-semibold mb-1">1. VBA Macro Syntax:</span>
                    <pre className="bg-[#090b11] p-2.5 rounded-lg text-[10px] text-slate-300 font-mono border border-[#222943]/40">
{`Application.ScreenUpdating = False
Application.DisplayAlerts = False
Application.EnableEvents = False
Application.Calculation = xlManual`}
                    </pre>
                  </div>
                  <div>
                    <span className="text-slate-400 block font-semibold mb-1">2. Equivalent .NET C# COM Interop:</span>
                    <pre className="bg-[#090b11] p-2.5 rounded-lg text-[10px] text-slate-300 font-mono border border-[#222943]/40">
{`_excelApp.ScreenUpdating = false;
_excelApp.DisplayAlerts = false;
_excelApp.EnableEvents = false;
_excelApp.Calculation = Excel.XlCalculation.xlCalculationManual;`}
                    </pre>
                  </div>
                  <p className="text-[11px] text-slate-400 leading-relaxed">
                    Always wrap operations in a C# `try-finally` block to restore original states even if the workbook loop throws exceptions, keeping the user's Excel environment intact!
                  </p>
                </div>
              </div>

              {/* PAGESETUP PROPERTIES MAPPING */}
              <div className="bg-[#121625]/90 border border-[#222943] p-5 rounded-xl space-y-3 shadow-lg">
                <h4 className="text-sm font-bold text-amber-400 border-b border-[#222943] pb-2 uppercase tracking-wide">PageSetup &amp; Printing Properties</h4>
                
                <div className="space-y-4 text-xs">
                  <div>
                    <span className="text-slate-400 block font-semibold mb-1">1. VBA Macro Page Setup:</span>
                    <pre className="bg-[#090b11] p-2.5 rounded-lg text-[10px] text-slate-300 font-mono border border-[#222943]/40">
{`With ActiveSheet.PageSetup
    .PrintArea = "A1:CU49"
    .Orientation = xlLandscape
    .PaperSize = xlPaperA4
    .Zoom = False
    .FitToPagesWide = 1
    .FitToPagesTall = 1
End With`}
                    </pre>
                  </div>
                  <div>
                    <span className="text-slate-400 block font-semibold mb-1">2. Equivalent .NET C# COM Interop:</span>
                    <pre className="bg-[#090b11] p-2.5 rounded-lg text-[10px] text-slate-300 font-mono border border-[#222943]/40">
{`Excel.PageSetup pageSetup = sheet.PageSetup;
pageSetup.PrintArea = "A1:CU49";
pageSetup.Orientation = Excel.XlPageOrientation.xlLandscape;
pageSetup.PaperSize = Excel.XlPaperSize.xlPaperA4;
pageSetup.Zoom = false; // MUST set zoom first
pageSetup.FitToPagesWide = 1;
pageSetup.FitToPagesTall = 1;`}
                    </pre>
                  </div>
                  <p className="text-[11px] text-slate-400 leading-relaxed">
                    In C#, the `.Zoom = false` property must be assigned BEFORE setting `FitToPagesWide` or `FitToPagesTall`, otherwise Excel ignores the page-fitting parameters!
                  </p>
                </div>
              </div>

            </div>

            {/* RELIABILITY & GARBAGE COLLECTION ADVICE */}
            <div className="bg-[#121625]/90 border border-[#222943] p-6 rounded-xl space-y-4 shadow-lg">
              <h4 className="text-sm font-bold text-amber-400 uppercase tracking-wide">Reliable COM Memory Management</h4>
              
              <div className="text-xs text-slate-400 space-y-3 leading-relaxed">
                <p>
                  The most common issue with Excel Interop inside desktop wrappers is **memory leakage** resulting in duplicate orphaned `EXCEL.EXE` background threads. This occurs because the .NET runtime wraps raw COM objects with a "Runtime Callable Wrapper" (RCW) which holds references until garbage collected.
                </p>
                <div className="p-4 bg-[#090b11] border border-[#222943] rounded-lg text-slate-300 font-mono text-[11px]">
                  <span className="text-amber-500 font-bold">// C# Sequential Cleanup Pattern</span><br />
                  {`try {
    // Excel workbook loops...
}
finally {
    // 1. Release leaf-level objects first
    if (pageSetup != null) Marshal.ReleaseComObject(pageSetup);
    if (sheet != null) Marshal.ReleaseComObject(sheet);
    if (sheets != null) Marshal.ReleaseComObject(sheets);
    if (workbook != null) {
        workbook.Close(SaveChanges: false);
        Marshal.ReleaseComObject(workbook);
    }
    
    // 2. Shut down the App host
    if (_excelApp != null) {
        _excelApp.Quit();
        Marshal.ReleaseComObject(_excelApp);
    }
    
    // 3. Force garbage collect
    GC.Collect();
    GC.WaitForPendingFinalizers();
}`}
                </div>
                <p>
                  Our codebase implements this complete structured pipeline cleanly inside the <code>ExcelService</code> class, giving you a completely bulletproof macro replacement script.
                </p>
              </div>
            </div>

          </div>
        )}

      </main>

      {/* FOOTER */}
      <footer className="bg-[#0a0b10] border-t border-[#1a1c2a] px-6 py-4 flex flex-col md:flex-row justify-between items-center text-xs text-slate-500 shrink-0">
        <span>© 2026 Excel Print Area &amp; Page Setup Manager. Corporate Grade VBA Replacement.</span>
        <div className="flex space-x-4 mt-2 md:mt-0 font-mono text-[10px]">
          <span>Target: .NET 8.0</span>
          <span>•</span>
          <span>UI: WPF Desktop App</span>
          <span>•</span>
          <span>C# Namespace: ExcelPrintAreaManager</span>
        </div>
      </footer>
    </div>
  );
}
