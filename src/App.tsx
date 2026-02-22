import React, { useState, useRef } from "react";
import { 
  Upload, 
  FileSpreadsheet, 
  Printer, 
  CheckCircle2, 
  AlertCircle, 
  Loader2,
  ChevronRight,
  Download,
  FileText
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";

interface ExcelData {
  invoices: string[];
  data: any[];
}

export default function App() {
  const [file, setFile] = useState<File | null>(null);
  const [excelData, setExcelData] = useState<ExcelData | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [startInvoice, setStartInvoice] = useState("");
  const [endInvoice, setEndInvoice] = useState("");
  const [generating, setGenerating] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const currentStep = excelData ? (generating ? 3 : 2) : 1;

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;
    
    setFile(selectedFile);
    setError(null);
    setLoading(true);

    const formData = new FormData();
    formData.append("file", selectedFile);

    try {
      const response = await fetch("/api/parse-excel", {
        method: "POST",
        body: formData,
      });

      const contentType = response.headers.get("content-type");
      if (contentType && contentType.includes("application/json")) {
        const result = await response.json();
        if (!response.ok) throw new Error(result.error || "Failed to parse Excel");
        setExcelData(result);
        if (result.invoices.length > 0) {
          setStartInvoice(result.invoices[0]);
          setEndInvoice(result.invoices[result.invoices.length - 1]);
        }
      } else {
        const text = await response.text();
        console.error("Non-JSON response:", text);
        throw new Error(`Server returned an unexpected response (Status ${response.status}). Please check if the API is correctly configured.`);
      }
    } catch (err: any) {
      setError(err.message);
      setExcelData(null);
    } finally {
      setLoading(false);
    }
  };

  const handleGenerate = async () => {
    if (!excelData || !startInvoice || !endInvoice) return;
    
    setGenerating(true);
    setError(null);

    try {
      const response = await fetch("/api/generate-labels", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          data: excelData.data,
          startInvoice,
          endInvoice
        }),
      });

      if (!response.ok) {
        const contentType = response.headers.get("content-type");
        if (contentType && contentType.includes("application/json")) {
          const result = await response.json();
          throw new Error(result.error || "Failed to generate labels");
        } else {
          const text = await response.text();
          console.error("Non-JSON error response:", text);
          throw new Error(`Server error (Status ${response.status}).`);
        }
      }

      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `labels_${startInvoice}_to_${endInvoice}.zip`;
      document.body.appendChild(a);
      a.click();
      window.URL.revokeObjectURL(url);
      document.body.removeChild(a);
    } catch (err: any) {
      setError(err.message);
    } finally {
      setGenerating(false);
    }
  };

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#1A1C1E] font-mango selection:bg-emerald-100">
      {/* Header */}
      <header className="bg-white border-b border-gray-200 sticky top-0 z-10">
        <div className="max-w-5xl mx-auto px-6 h-20 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-12 h-12 flex items-center justify-center">
              <img 
                src="/assets/Logo.png" 
                alt="Mindspark Logo" 
                className="w-full h-full object-contain"
                referrerPolicy="no-referrer"
              />
            </div>
            <div>
              <h1 className="text-xl font-bold tracking-tight">Mindspark Labelling</h1>
              <p className="text-xs text-gray-500 font-medium uppercase tracking-wider">Professional Shipping Solutions</p>
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-6 py-12">
        {/* Stepper */}
        <div className="flex items-center justify-between mb-12 max-w-2xl mx-auto relative px-4">
          <div className="absolute top-1/2 left-0 w-full h-0.5 bg-gray-200 -translate-y-1/2 z-0"></div>
          
          {[1, 2, 3].map((step) => (
            <div key={step} className="relative z-10 flex items-center justify-center bg-[#F8F9FA] px-4">
              <div className={`
                w-10 h-10 rounded-full flex items-center justify-center text-sm font-bold border-2 transition-all duration-300
                ${currentStep >= step 
                  ? 'bg-[#009661] border-[#009661] text-white' 
                  : 'bg-white border-gray-200 text-gray-400'}
              `}>
                {step}
              </div>
            </div>
          ))}
        </div>

        <div className="grid grid-cols-1 gap-12">
          
          {/* Main Content Area */}
          <div className="space-y-8 max-w-3xl mx-auto w-full">
            <section className="bg-white rounded-[40px] p-12 shadow-sm border border-gray-100 flex flex-col items-center text-center">
              <div className="w-20 h-20 bg-[#E9FBF4] rounded-2xl flex items-center justify-center mb-8">
                <Upload className="w-10 h-10 text-[#009661]" />
              </div>

              <h2 className="text-3xl font-bold mb-2">Upload Excel File</h2>
              <p className="text-gray-500 mb-10 text-lg">Select your .xlsx or .xls file containing invoice data</p>
              
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleFileChange}
                accept=".xlsx, .xls"
                className="hidden"
              />

              <button 
                onClick={() => fileInputRef.current?.click()}
                className={`
                  bg-[#111111] text-white px-10 py-5 rounded-[24px] font-bold text-xl
                  flex items-center gap-3 transition-all hover:bg-black active:scale-[0.98]
                  ${loading ? 'opacity-70 cursor-not-allowed' : ''}
                `}
                disabled={loading}
              >
                {loading ? <Loader2 className="w-6 h-6 animate-spin" /> : <FileSpreadsheet className="w-6 h-6" />}
                Select Excel File
              </button>

              {file && !loading && (
                <p className="mt-4 text-[#009661] font-bold flex items-center gap-2">
                  <CheckCircle2 className="w-5 h-5" />
                  {file.name}
                </p>
              )}
            </section>

            <AnimatePresence>
              {excelData && (
                <motion.section
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, y: 20 }}
                  className="bg-white rounded-[40px] p-10 shadow-sm border border-gray-100"
                >
                  <h3 className="text-2xl font-bold mb-8 flex items-center gap-3">
                    <ChevronRight className="w-6 h-6 text-[#009661]" />
                    Configure Range
                  </h3>
                  
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-8">
                    <div className="space-y-3">
                      <label className="text-sm font-bold text-gray-600 uppercase tracking-wider">Start Invoice</label>
                      <select 
                        value={startInvoice}
                        onChange={(e) => setStartInvoice(e.target.value)}
                        className="w-full bg-gray-50 border border-gray-200 rounded-2xl px-6 py-4 focus:ring-2 focus:ring-[#009661] outline-none transition-all text-lg"
                      >
                        {excelData.invoices.map(inv => (
                          <option key={inv} value={inv}>{inv}</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-3">
                      <label className="text-sm font-bold text-gray-600 uppercase tracking-wider">End Invoice</label>
                      <select 
                        value={endInvoice}
                        onChange={(e) => setEndInvoice(e.target.value)}
                        className="w-full bg-gray-50 border border-gray-200 rounded-2xl px-6 py-4 focus:ring-2 focus:ring-[#009661] outline-none transition-all text-lg"
                      >
                        {excelData.invoices.map(inv => (
                          <option key={inv} value={inv}>{inv}</option>
                        ))}
                      </select>
                    </div>
                  </div>

                  <button
                    onClick={handleGenerate}
                    disabled={generating}
                    className={`
                      w-full mt-10 py-5 rounded-[24px] font-bold text-xl
                      flex items-center justify-center gap-3
                      transition-all duration-300
                      ${generating 
                        ? 'bg-gray-100 text-gray-400 cursor-not-allowed' 
                        : 'bg-[#009661] text-white hover:bg-[#007d51] shadow-lg shadow-emerald-100 active:scale-[0.98]'}
                    `}
                  >
                    {generating ? (
                      <>
                        <Loader2 className="w-6 h-6 animate-spin" />
                        Generating Labels...
                      </>
                    ) : (
                      <>
                        <Download className="w-6 h-6" />
                        Generate & Download ZIP
                      </>
                    )}
                  </button>
                </motion.section>
              )}
            </AnimatePresence>

            {error && (
              <motion.div 
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                className="bg-red-50 border border-red-100 rounded-3xl p-6 flex items-start gap-4 text-red-700"
              >
                <AlertCircle className="w-6 h-6 mt-0.5 flex-shrink-0" />
                <p className="text-lg font-medium">{error}</p>
              </motion.div>
            )}
          </div>

        </div>
      </main>

      <footer className="max-w-5xl mx-auto px-6 py-12 border-t border-gray-200 mt-12">
        <div className="flex flex-col md:flex-row justify-between items-center gap-6">
          <div className="flex items-center gap-2 opacity-50">
            <img src="/assets/Logo.png" alt="Logo" className="w-6 h-6 object-contain" />
            <span className="font-bold text-sm">Mindspark Labelling</span>
          </div>
          <p className="text-sm text-gray-400">© 2024 Mindspark Solutions. All rights reserved.</p>
        </div>
      </footer>
    </div>
  );
}
