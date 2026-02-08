
import React, { useState, useRef, useMemo, useEffect } from 'react';
import { Plus, Upload, Download, Filter, Maximize2, Trash2, ChevronDown, CheckCircle2, Loader2, X, AlertCircle } from 'lucide-react';
import { ComposedChart, Bar, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts';
import * as XLSX from 'xlsx';
import { COST_BREAKDOWN_DATA, MOCK_CHART_DATA } from '../../constants';
import { CostItem } from '../../types';

interface ModalProps {
  isOpen: boolean;
  onClose: () => void;
  title: string;
  children: React.ReactNode;
}

const Modal: React.FC<ModalProps> = ({ isOpen, onClose, title, children }) => {
  if (!isOpen) return null;
  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center p-4">
      <div className="fixed inset-0 bg-black/40 backdrop-blur-sm" onClick={onClose}></div>
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-md relative z-10 animate-in zoom-in-95 duration-200">
        <div className="p-6 border-b border-gray-100 flex items-center justify-between">
          <h3 className="font-bold text-gray-900">{title}</h3>
          <button onClick={onClose} className="p-1 hover:bg-gray-100 rounded-full text-gray-400 transition-colors">
            <X size={20} />
          </button>
        </div>
        <div className="p-6">
          {children}
        </div>
      </div>
    </div>
  );
};

const STORAGE_KEY = 'ai_qs_cost_data';
const COLS_STORAGE_KEY = 'ai_qs_cost_columns';

const CostReportDashboard = () => {
  const [data, setData] = useState<CostItem[]>(() => {
    const saved = localStorage.getItem(STORAGE_KEY);
    return saved ? JSON.parse(saved) : COST_BREAKDOWN_DATA;
  });
  
  const [columns, setColumns] = useState<string[]>(() => {
    const saved = localStorage.getItem(COLS_STORAGE_KEY);
    return saved ? JSON.parse(saved) : [
      'ICMS2', 'Item', 'Contract Sum', 'Certified Payments', 
      'Accrued Payments', 'Total Expenditure', 'Variance Total', 
      'Variance Period', 'Updated At'
    ];
  });
  
  // States for modals
  const [isUploading, setIsUploading] = useState(false);
  const [mappingStep, setMappingStep] = useState<'none' | 'mapping' | 'success' | 'error'>('none');
  const [uploadError, setUploadError] = useState('');
  const [notification, setNotification] = useState<{message: string, type: 'success' | 'info'} | null>(null);
  
  const [isColModalOpen, setIsColModalOpen] = useState(false);
  const [isSectionModalOpen, setIsSectionModalOpen] = useState(false);
  const [newVal, setNewVal] = useState('');

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Sync with simulated backend
  useEffect(() => {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
  }, [data]);

  useEffect(() => {
    localStorage.setItem(COLS_STORAGE_KEY, JSON.stringify(columns));
  }, [columns]);

  const showNotification = (message: string, type: 'success' | 'info' = 'success') => {
    setNotification({ message, type });
    setTimeout(() => setNotification(null), 3000);
  };

  const handleUploadClick = () => {
    fileInputRef.current?.click();
  };

  const handleFileChange = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const validExtensions = ['.xlsx', '.xls', '.csv'];
    const fileName = file.name.toLowerCase();
    if (!validExtensions.some(ext => fileName.endsWith(ext))) {
      alert("Invalid file type. Please upload an Excel or CSV file.");
      return;
    }

    setIsUploading(true);
    setMappingStep('mapping');
    setUploadError('');

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const bstr = e.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const rawJson = XLSX.utils.sheet_to_json(worksheet);

        if (rawJson.length === 0) {
          throw new Error("The uploaded file is empty.");
        }

        const mappedData: CostItem[] = (rawJson as any[]).map((row, idx) => {
          return {
            icms2: row.ICMS2 || row['ICMS Code'] || `U.${idx + 1}`,
            item: row.Item || row['Item Name'] || row.Description || 'Unknown Item',
            contractSum: Number(row['Contract Sum'] || row.Sum || 0),
            certifiedPayments: Number(row['Certified Payments'] || row.Certified || 0),
            accruedPayments: Number(row['Accrued Payments'] || row.Accrued || 0),
            totalExpenditure: Number(row['Total Expenditure'] || row.Total || 0),
            varianceTotal: Number(row['Variance Total'] || 0),
            variancePeriod: Number(row['Variance Period'] || 0),
            updatedAt: new Date().toLocaleDateString(),
            updatedBy: 'Patrick (via Upload)'
          };
        });

        setTimeout(() => {
          setData(prev => [...mappedData, ...prev]);
          setIsUploading(false);
          setMappingStep('success');
        }, 1200);

      } catch (err: any) {
        setUploadError(err.message || "Failed to parse Excel file.");
        setMappingStep('error');
        setIsUploading(false);
      }
    };

    reader.onerror = () => {
      setUploadError("Error reading file.");
      setMappingStep('error');
      setIsUploading(false);
    };

    reader.readAsBinaryString(file);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleDownloadExcel = () => {
    showNotification('Preparing download...', 'info');
    setTimeout(() => {
      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Cost Report");
      XLSX.writeFile(wb, "cost_report_export.xlsx");
    }, 800);
  };

  const handleAddColumn = (e: React.FormEvent) => {
    e.preventDefault();
    const name = newVal.trim();
    if (name) {
      if (columns.includes(name)) {
        alert("Column already exists.");
        return;
      }
      setColumns(prev => [...prev, name]);
      setIsColModalOpen(false);
      setNewVal('');
      showNotification(`Column "${name}" added successfully.`);
    }
  };

  const handleAddSection = (e: React.FormEvent) => {
    e.preventDefault();
    const name = newVal.trim();
    if (name) {
      const newItem: CostItem = {
        icms2: 'SECTION',
        item: `--- ${name.toUpperCase()} ---`,
        contractSum: 0,
        certifiedPayments: 0,
        accruedPayments: 0,
        totalExpenditure: 0,
        varianceTotal: 0,
        variancePeriod: 0,
        updatedAt: '-',
        updatedBy: '-'
      };
      setData(prev => [...prev, newItem]);
      setIsSectionModalOpen(false);
      setNewVal('');
      showNotification(`Section "${name}" created.`);
    }
  };

  const handleDeleteRow = (index: number) => {
    setData(prev => prev.filter((_, i) => i !== index));
    showNotification('Row removed.');
  };

  return (
    <div className="relative space-y-8 animate-in fade-in duration-500 pb-12">
      {/* Modals for new column and section */}
      <Modal 
        isOpen={isColModalOpen} 
        onClose={() => setIsColModalOpen(false)} 
        title="Add New Column"
      >
        <form onSubmit={handleAddColumn} className="space-y-4">
          <div>
            <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Column Name</label>
            <input 
              required
              autoFocus
              type="text"
              placeholder="e.g. Projected Cost"
              className="w-full px-4 py-2.5 bg-gray-50 border border-gray-200 rounded-lg focus:ring-2 focus:ring-green-500/20 focus:outline-none text-sm"
              value={newVal}
              onChange={e => setNewVal(e.target.value)}
            />
          </div>
          <button type="submit" className="w-full bg-[#22c55e] text-white py-3 rounded-xl font-bold text-sm hover:bg-green-600 transition-colors">
            Add Column
          </button>
        </form>
      </Modal>

      <Modal 
        isOpen={isSectionModalOpen} 
        onClose={() => setIsSectionModalOpen(false)} 
        title="Add New Section Header"
      >
        <form onSubmit={handleAddSection} className="space-y-4">
          <div>
            <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Section Title</label>
            <input 
              required
              autoFocus
              type="text"
              placeholder="e.g. Interior Finishes"
              className="w-full px-4 py-2.5 bg-gray-50 border border-gray-200 rounded-lg focus:ring-2 focus:ring-green-500/20 focus:outline-none text-sm"
              value={newVal}
              onChange={e => setNewVal(e.target.value)}
            />
          </div>
          <button type="submit" className="w-full bg-[#22c55e] text-white py-3 rounded-xl font-bold text-sm hover:bg-green-600 transition-colors">
            Add Section
          </button>
        </form>
      </Modal>

      {/* Notification Toast */}
      {notification && (
        <div className="fixed top-20 right-8 z-50 flex items-center space-x-3 bg-white border border-gray-100 shadow-2xl p-4 rounded-xl animate-in slide-in-from-right duration-300">
          <div className={`p-2 rounded-full ${notification.type === 'success' ? 'bg-green-100 text-green-600' : 'bg-blue-100 text-blue-600'}`}>
            <CheckCircle2 size={20} />
          </div>
          <div>
            <p className="text-sm font-bold text-gray-900">{notification.message}</p>
            <p className="text-[10px] text-gray-500">Synced to cloud storage.</p>
          </div>
        </div>
      )}

      {/* Mapping Loading Overlay */}
      {mappingStep === 'mapping' && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-md flex items-center justify-center p-6 text-center">
          <div className="bg-white p-8 rounded-3xl shadow-2xl flex flex-col items-center space-y-6 max-w-sm w-full animate-in zoom-in-95">
            <Loader2 className="animate-spin text-green-500 w-16 h-16" />
            <div className="space-y-2">
              <p className="font-bold text-xl text-gray-900">Uploading File...</p>
              <p className="text-sm text-gray-500">We are processing your Excel data and mapping items to your project requirements.</p>
            </div>
          </div>
        </div>
      )}

      {mappingStep === 'success' && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-md flex items-center justify-center p-6 text-center">
          <div className="bg-white p-8 rounded-3xl shadow-2xl flex flex-col items-center space-y-6 max-w-sm w-full animate-in zoom-in-95">
            <div className="h-16 w-16 bg-green-100 rounded-full flex items-center justify-center">
              <CheckCircle2 className="text-green-500" size={40} />
            </div>
            <div className="space-y-2">
              <p className="font-bold text-xl text-gray-900">Success!</p>
              <p className="text-sm text-gray-500">File uploaded and data imported into the project cost report.</p>
            </div>
            <button onClick={() => setMappingStep('none')} className="w-full py-3 bg-gray-900 text-white font-bold rounded-xl">Awesome</button>
          </div>
        </div>
      )}

      <input type="file" ref={fileInputRef} className="hidden" accept=".xlsx,.xls,.csv" onChange={handleFileChange} />

      {/* Header Section */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <h2 className="text-xl font-bold text-gray-900">Albert House - Cost Reporting</h2>
        <div className="flex items-center space-x-3">
          <button 
            onClick={handleUploadClick}
            className="flex items-center space-x-2 bg-gray-900 text-white px-4 py-2 rounded-lg text-xs font-bold hover:bg-black transition-all transform active:scale-95 shadow-md"
          >
            <Upload size={16} />
            <span>Upload Spreadsheet</span>
          </button>
          <button 
            onClick={handleDownloadExcel}
            className="flex items-center space-x-2 bg-white border border-gray-200 text-gray-700 px-4 py-2 rounded-lg text-xs font-bold hover:bg-gray-50 transition-colors"
          >
            <Download size={16} />
            <span>Download Template</span>
          </button>
        </div>
      </div>

      {/* Breakdown Table */}
      <div className="bg-white rounded-xl border border-gray-100 shadow-sm overflow-hidden">
        <div className="p-4 bg-gray-50 flex items-center justify-between border-b border-gray-100">
           <h4 className="text-xs font-bold text-gray-900 uppercase">Project Financial Breakdown</h4>
           <div className="flex items-center space-x-2">
             <button 
               onClick={() => { setIsColModalOpen(true); setNewVal(''); }}
               className="flex items-center space-x-1 px-3 py-1.5 bg-white border border-gray-200 rounded text-[10px] font-bold text-gray-700 hover:bg-gray-100 transition-colors shadow-sm"
             >
               <Plus size={12} /> <span>Add column</span>
             </button>
             <button 
               onClick={() => { setIsSectionModalOpen(true); setNewVal(''); }}
               className="flex items-center space-x-1 px-3 py-1.5 bg-white border border-gray-200 rounded text-[10px] font-bold text-gray-700 hover:bg-gray-100 transition-colors shadow-sm"
             >
               <Plus size={12} /> <span>Add section</span>
             </button>
             <div className="h-6 w-px bg-gray-200 mx-2"></div>
             <button className="p-1.5 text-gray-400 hover:text-gray-900 transition-colors"><Maximize2 size={14}/></button>
             <button className="p-1.5 text-gray-400 hover:text-gray-900 transition-colors"><Filter size={14}/></button>
           </div>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-[10px] text-left">
            <thead className="bg-[#fdfdfd]">
              <tr className="border-b border-gray-100">
                {columns.map((col, idx) => (
                  <th key={idx} className="px-4 py-3 font-bold text-gray-400 uppercase tracking-tight whitespace-nowrap">
                    {col}
                  </th>
                ))}
                <th className="px-4 py-3 font-bold text-gray-400 uppercase tracking-tight text-right w-12"></th>
              </tr>
            </thead>
            <tbody>
              {data.map((row, idx) => (
                <tr key={idx} className={`border-b border-gray-50 hover:bg-gray-50/50 transition-colors ${row.icms2 === 'SECTION' ? 'bg-gray-100/40 font-bold' : ''}`}>
                   {columns.map((col, colIdx) => {
                     let val: any = '-';
                     if (col === 'ICMS2') val = row.icms2;
                     else if (col === 'Item') val = row.item;
                     else if (col === 'Contract Sum') val = row.contractSum ? `£${row.contractSum.toLocaleString()}` : '-';
                     else if (col === 'Certified Payments') val = row.certifiedPayments ? `£${row.certifiedPayments.toLocaleString()}` : '-';
                     else if (col === 'Accrued Payments') val = row.accruedPayments ? `£${row.accruedPayments.toLocaleString()}` : '-';
                     else if (col === 'Total Expenditure') val = row.totalExpenditure ? `£${row.totalExpenditure.toLocaleString()}` : '-';
                     else if (col === 'Variance Total') val = row.varianceTotal ? `£${row.varianceTotal.toLocaleString()}` : '-';
                     else if (col === 'Variance Period') val = row.variancePeriod ? `£${row.variancePeriod.toLocaleString()}` : '-';
                     else if (col === 'Updated At') val = row.updatedAt;
                     else val = row[col] || '-';

                     if (row.icms2 === 'SECTION' && col !== 'Item' && col !== 'ICMS2') val = '-';

                     return (
                       <td key={colIdx} className={`px-4 py-3 ${row.icms2 === 'SECTION' && col === 'Item' ? 'text-[#22c55e]' : 'text-gray-700'}`}>
                         {val}
                       </td>
                     );
                   })}
                   <td className="px-4 py-3 text-right">
                     <button onClick={() => handleDeleteRow(idx)} className="p-1.5 text-gray-300 hover:text-red-500"><Trash2 size={14}/></button>
                   </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Cashflow Visuals */}
      <div className="bg-white p-8 rounded-xl border border-gray-100 shadow-sm">
        <h4 className="text-sm font-bold text-gray-900 mb-8">Cashflow Forecast vs Actual</h4>
        <div className="h-80 w-full">
           <ResponsiveContainer width="100%" height="100%">
             <ComposedChart data={MOCK_CHART_DATA}>
               <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f1f1" />
               <XAxis dataKey="name" fontSize={10} axisLine={false} tickLine={false} />
               <YAxis fontSize={10} axisLine={false} tickLine={false} />
               <Tooltip />
               <Bar dataKey="monthly" name="Monthly Progress" fill="#82ca9d" barSize={40} />
               <Line type="monotone" dataKey="cumulative" name="Cumulative Total" stroke="#22c55e" strokeWidth={3} dot={{ r: 4 }} />
             </ComposedChart>
           </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
};

export default CostReportDashboard;
