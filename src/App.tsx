/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileSpreadsheet, 
  Download, 
  Users, 
  Clock, 
  AlertCircle,
  CheckCircle2,
  ChevronRight,
  Search,
  Calendar,
  Timer
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

// --- Utility ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

// --- Types ---
interface AttendanceRecord {
  employeeId: string;
  name: string;
  date: string;
  checkIn: string; // HH:mm
  checkOut: string; // HH:mm
  shiftName: string;
  shiftStart: string; // HH:mm
  shiftEnd: string; // HH:mm
  lateMinutes: number;
  earlyExitMinutes: number;
}

interface EmployeeSummary {
  employeeId: string;
  name: string;
  totalDays: number;
  totalLateMinutes: number;
  totalLateHours: number;
  totalEarlyExitMinutes: number;
  totalEarlyExitHours: number;
  totalOTMinutes: number;
  totalOTHours: number;
  records: AttendanceRecord[];
}

// --- Helper Functions ---
const timeToMinutes = (time: string): number => {
  if (!time || time === '--:--') return 0;
  const [hours, minutes] = time.split(':').map(Number);
  return (hours || 0) * 60 + (minutes || 0);
};

const minutesToHours = (minutes: number): number => {
  const h = Math.floor(minutes / 60);
  const m = Math.round(minutes % 60);
  // Return in H.mm format (e.g., 65 minutes -> 1.05)
  return h + m / 100;
};

const parseShiftTimes = (shiftName: string): { start: string; end: string } => {
  const regex = /(\d{1,2})[.:](\d{2})\s*-\s*(\d{1,2})[.:](\d{2})/;
  const match = shiftName.match(regex);
  if (match) {
    const startH = match[1].padStart(2, '0');
    const startM = match[2];
    const endH = match[3].padStart(2, '0');
    const endM = match[4];
    return { start: `${startH}:${startM}`, end: `${endH}:${endM}` };
  }
  return { start: "08:00", end: "17:00" }; // Default
};

const isValidTime = (time: string): boolean => {
  if (!time) return false;
  return /^([01]\d|2[0-3]):([0-5]\d)$/.test(time);
};

const extractTime = (dateTimeStr: string): string => {
  if (!dateTimeStr || dateTimeStr === 'undefined' || dateTimeStr === 'null' || dateTimeStr === '--:--' || dateTimeStr.trim() === '') return "";
  
  const cleanStr = dateTimeStr.trim();
  
  // Handle "DD/MM/YYYY HH:mm:ss"
  const timePart = cleanStr.split(' ')[1];
  if (timePart) {
    const [h, m] = timePart.split(':');
    if (h && m) return `${h.padStart(2, '0')}:${m.padStart(2, '0')}`;
  }
  
  // Handle "HH:mm" or "HH.mm"
  if (cleanStr.includes(':') || cleanStr.includes('.')) {
    const clean = cleanStr.replace('.', ':');
    const [h, m] = clean.split(':');
    // Basic validation for numbers
    if (isNaN(Number(h)) || isNaN(Number(m))) return "";
    return `${h.padStart(2, '0')}:${m.padStart(2, '0')}`;
  }
  return "";
};

const isOTShift = (shiftName: string): boolean => {
  const name = shiftName.toUpperCase();
  return name.includes('OT') || name.includes('โอที');
};

const calculateLate = (checkIn: string, shiftStart: string, shiftName: string): number => {
  if (!checkIn || !shiftStart) return 0;
  const checkInMin = timeToMinutes(checkIn);
  const startMin = timeToMinutes(shiftStart);
  
  let diff = checkInMin - startMin;
  // Handle midnight wrap (if difference is > 12 hours, assume it's a wrap)
  if (diff < -720) diff += 1440;
  if (diff > 720) diff -= 1440;
  
  return Math.max(0, diff);
};

const calculateEarlyExit = (checkOut: string, shiftEnd: string): number => {
  if (!checkOut || !shiftEnd) return 0;
  const checkOutMin = timeToMinutes(checkOut);
  const endMin = timeToMinutes(shiftEnd);
  
  let diff = endMin - checkOutMin;
  // Handle midnight wrap
  if (diff < -720) diff += 1440;
  if (diff > 720) diff -= 1440;
  
  return Math.max(0, diff);
};

const formatDate = (dateStr: string): string => {
  if (!dateStr || dateStr === 'undefined' || dateStr === 'null') return "";
  
  // Handle Excel date serial numbers if they come through as strings
  if (/^\d{5}(\.\d+)?$/.test(dateStr)) {
    const date = new Date((Number(dateStr) - 25569) * 86400 * 1000);
    const d = date.getDate().toString().padStart(2, '0');
    const m = (date.getMonth() + 1).toString().padStart(2, '0');
    const y = date.getFullYear();
    return `${d}/${m}/${y}`;
  }

  // Try parsing common formats
  const date = new Date(dateStr);
  if (!isNaN(date.getTime())) {
    const d = date.getDate().toString().padStart(2, '0');
    const m = (date.getMonth() + 1).toString().padStart(2, '0');
    const y = date.getFullYear();
    return `${d}/${m}/${y}`;
  }

  // Fallback for DD/MM/YYYY or YYYY-MM-DD strings that Date() might struggle with depending on locale
  const parts = dateStr.split(/[ T/-]/);
  if (parts.length >= 3) {
    if (parts[0].length === 4) { // YYYY-MM-DD
      return `${parts[2].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[0]}`;
    } else if (parts[2].length === 4) { // DD-MM-YYYY
      return `${parts[0].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[2]}`;
    }
  }
  
  return dateStr;
};

const calculateOTMinutes = (record: AttendanceRecord): number => {
  if (!record.checkOut || !record.checkIn || !record.shiftStart || !record.shiftEnd) return 0;
  
  const isOT = isOTShift(record.shiftName);
  // Only count OT if the shift is explicitly marked as an OT shift
  if (!isOT) return 0;

  let checkInMin = timeToMinutes(record.checkIn);
  let checkOutMin = timeToMinutes(record.checkOut);
  let shiftStartMin = timeToMinutes(record.shiftStart);
  let shiftEndMin = timeToMinutes(record.shiftEnd);
  
  // Handle midnight wrap for checkOut
  if (checkOutMin < checkInMin) {
    checkOutMin += 1440;
  }
  
  // Handle midnight wrap for shiftEnd
  if (shiftEndMin < shiftStartMin) {
    shiftEndMin += 1440;
  }

  // For OT shifts, we only count the time worked WITHIN the requested shift window
  const effectiveStart = Math.max(checkInMin, shiftStartMin);
  const effectiveEnd = Math.min(checkOutMin, shiftEndMin);
  return Math.max(0, effectiveEnd - effectiveStart);
};

export default function App() {
  const [data, setData] = useState<AttendanceRecord[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [selectedEmployee, setSelectedEmployee] = useState<string | null>(null);

  // --- File Handling ---
  const handleFileUpload = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const bstr = e.target?.result;
      const workbook = XLSX.read(bstr, { type: 'binary' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const json = XLSX.utils.sheet_to_json(worksheet) as any[];

      const mappedData: AttendanceRecord[] = json.map((row: any) => {
        const shiftName = String(row['ShiftName'] || row['กะงาน'] || '');
        const { start, end } = parseShiftTimes(shiftName);
        
        // Helper to convert H.mm format (e.g., 0.02 for 2 mins, 1.05 for 65 mins) to raw minutes
        const excelTimeToMinutes = (val: any): number => {
          if (val === undefined || val === null || val === '') return 0;
          
          // Handle string format like "12:22" or "12.22"
          if (typeof val === 'string') {
            if (val.includes(':')) {
              const [h, m] = val.split(':').map(Number);
              return (h || 0) * 60 + (m || 0);
            }
            if (val.includes('.')) {
              const [h, m] = val.split('.').map(Number);
              // If it's something like "0.5", we need to be careful. 
              // Usually in these templates "0.5" means 5 minutes, not 30.
              // So we treat it as H.mm
              return (h || 0) * 60 + (m || 0);
            }
          }
          
          const num = Number(val);
          if (isNaN(num)) return 0;
          
          // If the value is a number, we assume it's in H.mm format (e.g., 12.22)
          // because that's what the user's template shows.
          const h = Math.floor(num);
          const m = Math.round((num - h) * 100);
          return (h * 60) + m;
        };

        const checkIn = extractTime(String(row['TimeIn1'] || row['Check In'] || row['เวลาเข้า'] || ''));
        const checkOut = extractTime(String(row['TimeOut1'] || row['Check Out'] || row['เวลาออก'] || ''));

        // Both must be present to count working day, late, or early exit
        const hasBoth = checkIn !== "" && checkOut !== "";

        // Prioritize Excel columns if they exist
        const lateFromExcel = row['TimeIn1Late'] !== undefined ? excelTimeToMinutes(row['TimeIn1Late']) : null;
        const earlyFromExcel = row['TimeOut1Before'] !== undefined ? excelTimeToMinutes(row['TimeOut1Before']) : null;

        return {
          employeeId: String(row['EmpCode'] || row['EmployeeID'] || row['Employee ID'] || row['รหัสพนักงาน'] || ''),
          name: String(row['FullName'] || row['Name'] || row['ชื่อ'] || ''),
          date: formatDate(String(row['WorkDate'] || row['Date'] || row['วันที่'] || '')),
          checkIn,
          checkOut,
          shiftName,
          shiftStart: start,
          shiftEnd: end,
          lateMinutes: hasBoth ? (lateFromExcel !== null ? lateFromExcel : calculateLate(checkIn, start, shiftName)) : 0,
          earlyExitMinutes: hasBoth ? (earlyFromExcel !== null ? earlyFromExcel : calculateEarlyExit(checkOut, end)) : 0
        };
      }).filter(r => r.employeeId && r.date);

      setData(mappedData);
    };
    reader.readAsBinaryString(file);
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
      handleFileUpload(file);
    }
  }, []);

  // --- Calculation Logic ---
  const summaries = useMemo(() => {
    const empMap = new Map<string, EmployeeSummary>();

    data.forEach(record => {
      if (!empMap.has(record.employeeId)) {
        empMap.set(record.employeeId, {
          employeeId: record.employeeId,
          name: record.name,
          totalDays: 0,
          totalLateMinutes: 0,
          totalLateHours: 0,
          totalEarlyExitMinutes: 0,
          totalEarlyExitHours: 0,
          totalOTMinutes: 0,
          totalOTHours: 0,
          records: []
        });
      }

      const summary = empMap.get(record.employeeId)!;
      summary.records.push(record);

      const hasBoth = isValidTime(record.checkIn) && isValidTime(record.checkOut);

      if (hasBoth) {
        const isOT = isOTShift(record.shiftName);
        
        // Only count as a working day and calculate late/early exit if it's NOT an OT shift
        if (!isOT) {
          summary.totalDays += 1;
          summary.totalLateMinutes += record.lateMinutes;
          summary.totalEarlyExitMinutes += record.earlyExitMinutes;
          
          summary.totalLateHours = minutesToHours(summary.totalLateMinutes);
          summary.totalEarlyExitHours = minutesToHours(summary.totalEarlyExitMinutes);
        }
        
        // Accumulate OT minutes and convert to hours
        summary.totalOTMinutes += calculateOTMinutes(record);
        summary.totalOTHours = minutesToHours(summary.totalOTMinutes);
      }
    });

    return Array.from(empMap.values());
  }, [data]);

  const filteredSummaries = summaries.filter(s => 
    s.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
    s.employeeId.includes(searchTerm)
  );

  // --- Export ---
  const exportToExcel = () => {
    const exportData = summaries.map(s => ({
      'Employee ID': s.employeeId,
      'Name': s.name,
      'Working Days': s.totalDays,
      'Late (Hours)': s.totalLateHours.toFixed(2) + 'h',
      'Early Exit (Hours)': s.totalEarlyExitHours.toFixed(2) + 'h',
      'OT Hours': s.totalOTHours.toFixed(2) + 'h',
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Attendance Summary");
    XLSX.writeFile(workbook, `Attendance_Summary_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const downloadTemplate = () => {
    const templateData = [
      { 
        'EmpCode': 'EMP001', 
        'FullName': 'John Doe', 
        'ShiftName': 'กะ 08.00-17.00', 
        'WorkDate': '2024-03-01', 
        'TimeIn1': '2024-03-01 08:05:00', 
        'TimeIn1Late': 5,
        'TimeOut1': '2024-03-01 17:30:00',
        'TimeOut1Before': 0
      },
      { 
        'EmpCode': 'EMP002', 
        'FullName': 'Jane Smith', 
        'ShiftName': 'กะ 08.00-17.00', 
        'WorkDate': '2024-03-01', 
        'TimeIn1': '2024-03-01 07:55:00', 
        'TimeIn1Late': 0,
        'TimeOut1': '2024-03-01 16:50:00',
        'TimeOut1Before': 10
      },
    ];
    const worksheet = XLSX.utils.json_to_sheet(templateData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Template");
    
    // Manual download approach for better compatibility
    const excelBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = "Attendance_Template.xlsx";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-[#F5F5F5] text-[#1A1A1A] font-sans">
      {/* Header */}
      <header className="bg-white border-b border-black/5 px-8 py-6 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto flex justify-between items-center">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-black rounded-xl flex items-center justify-center text-white">
              <Users size={20} />
            </div>
            <div>
              <h1 className="text-xl font-semibold tracking-tight">HR Attendance System</h1>
              <p className="text-xs text-black/40 uppercase tracking-widest font-medium">Daily Wage Calculator</p>
            </div>
          </div>
          
          {data.length > 0 ? (
            <div className="flex items-center gap-3">
              <button 
                onClick={downloadTemplate}
                className="flex items-center gap-2 border border-black/10 px-5 py-2.5 rounded-full text-sm font-medium hover:bg-black/5 transition-all"
              >
                <FileSpreadsheet size={16} />
                Get Template
              </button>
              <button 
                onClick={exportToExcel}
                className="flex items-center gap-2 bg-black text-white px-5 py-2.5 rounded-full text-sm font-medium hover:bg-black/80 transition-all shadow-sm"
              >
                <Download size={16} />
                Export Results
              </button>
            </div>
          ) : (
            <button 
              onClick={downloadTemplate}
              className="flex items-center gap-2 border border-black/10 px-5 py-2.5 rounded-full text-sm font-medium hover:bg-black/5 transition-all"
            >
              <FileSpreadsheet size={16} />
              Get Template
            </button>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto p-8 space-y-8">
        {/* Upload Section */}
        {data.length === 0 ? (
          <motion.div 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="max-w-2xl mx-auto"
          >
            <div 
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={onDrop}
              className={cn(
                "border-2 border-dashed rounded-3xl p-12 flex flex-col items-center text-center transition-all duration-300",
                isDragging ? "border-black bg-black/5 scale-[1.02]" : "border-black/10 bg-white hover:border-black/20"
              )}
            >
              <div className="w-16 h-16 bg-black/5 rounded-2xl flex items-center justify-center mb-6">
                <Upload className={cn("text-black transition-transform duration-300", isDragging && "translate-y-[-4px]")} size={32} />
              </div>
              <h2 className="text-2xl font-semibold mb-2">Import Attendance Data</h2>
              <p className="text-black/50 mb-8 max-w-sm">
                Drag and drop your Excel file here, or click to browse. 
                Ensure your file includes EmployeeID, FullName, WorkDate, ShiftName, TimeIn1, and TimeOut1.
              </p>
              
              <div className="flex gap-4">
                <label className="cursor-pointer bg-black text-white px-8 py-3 rounded-full text-sm font-medium hover:bg-black/80 transition-all">
                  Browse Files
                  <input 
                    type="file" 
                    className="hidden" 
                    accept=".xlsx, .xls"
                    onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
                  />
                </label>
              </div>
            </div>
            
            <div className="mt-12 grid grid-cols-3 gap-6">
              {[
                { icon: <CheckCircle2 size={18} />, title: "Auto-Counting", desc: "Counts working days automatically" },
                { icon: <Clock size={18} />, title: "Shift Detection", desc: "Automatically detects shift times from ShiftName" },
                { icon: <Timer size={18} />, title: "Dynamic OT", desc: "Calculates OT based on the specific shift end time" },
              ].map((feature, i) => (
                <div key={i} className="bg-white p-6 rounded-2xl border border-black/5">
                  <div className="text-black mb-3">{feature.icon}</div>
                  <h3 className="font-semibold text-sm mb-1">{feature.title}</h3>
                  <p className="text-xs text-black/40 leading-relaxed">{feature.desc}</p>
                </div>
              ))}
            </div>
          </motion.div>
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
            {/* Left Column: Summary List */}
            <div className="lg:col-span-2 space-y-6">
              <div className="bg-white rounded-3xl border border-black/5 overflow-hidden shadow-sm">
                <div className="p-6 border-b border-black/5 flex justify-between items-center">
                  <h2 className="font-semibold flex items-center gap-2">
                    <Users size={18} />
                    Employee Summaries
                  </h2>
                  <div className="relative">
                    <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-black/30" size={14} />
                    <input 
                      type="text"
                      placeholder="Search employee..."
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      className="pl-9 pr-4 py-2 bg-black/5 rounded-full text-xs focus:outline-none focus:ring-1 focus:ring-black/10 w-64"
                    />
                  </div>
                </div>
                
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-black/[0.02] text-[10px] uppercase tracking-widest font-bold text-black/40">
                        <th className="px-6 py-4">Employee</th>
                        <th className="px-6 py-4">Days</th>
                        <th className="px-6 py-4">Late (h)</th>
                        <th className="px-6 py-4">Early (h)</th>
                        <th className="px-6 py-4">OT (h)</th>
                        <th className="px-6 py-4"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-black/5">
                      {filteredSummaries.map((emp) => (
                        <tr 
                          key={emp.employeeId}
                          onClick={() => setSelectedEmployee(emp.employeeId)}
                          className={cn(
                            "group cursor-pointer transition-colors",
                            selectedEmployee === emp.employeeId ? "bg-black/5" : "hover:bg-black/[0.01]"
                          )}
                        >
                          <td className="px-6 py-4">
                            <div className="flex items-center gap-3">
                              <div className="w-8 h-8 rounded-full bg-black/5 flex items-center justify-center text-[10px] font-bold">
                                {emp.name.charAt(0)}
                              </div>
                              <div>
                                <div className="text-sm font-medium">{emp.name}</div>
                                <div className="text-[10px] text-black/40 font-mono">{emp.employeeId}</div>
                              </div>
                            </div>
                          </td>
                          <td className="px-6 py-4 text-sm font-medium">{emp.totalDays}</td>
                          <td className="px-6 py-4">
                            <span className={cn(
                              "text-xs font-medium px-2 py-0.5 rounded-full",
                              emp.totalLateHours > 0 ? "text-red-600 bg-red-50" : "text-emerald-600 bg-emerald-50"
                            )}>
                              {emp.totalLateHours.toFixed(2)}
                            </span>
                          </td>
                          <td className="px-6 py-4">
                            <span className={cn(
                              "text-xs font-medium px-2 py-0.5 rounded-full",
                              emp.totalEarlyExitHours > 0 ? "text-amber-600 bg-amber-50" : "text-black/40"
                            )}>
                              {emp.totalEarlyExitHours.toFixed(2)}
                            </span>
                          </td>
                          <td className="px-6 py-4 text-xs font-mono font-medium">{emp.totalOTHours.toFixed(2)}</td>
                          <td className="px-6 py-4 text-right">
                            <ChevronRight size={14} className={cn(
                              "text-black/20 transition-transform",
                              selectedEmployee === emp.employeeId && "translate-x-1 text-black"
                            )} />
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            {/* Right Column: Detailed View */}
            <div className="space-y-6">
              <AnimatePresence mode="wait">
                {selectedEmployee ? (
                  <motion.div 
                    key={selectedEmployee}
                    initial={{ opacity: 0, x: 20 }}
                    animate={{ opacity: 1, x: 0 }}
                    exit={{ opacity: 0, x: 20 }}
                    className="bg-white rounded-3xl border border-black/5 p-6 shadow-sm sticky top-28"
                  >
                    <div className="flex justify-between items-start mb-6">
                      <div>
                        <h3 className="text-lg font-semibold">{summaries.find(s => s.employeeId === selectedEmployee)?.name}</h3>
                        <p className="text-xs text-black/40 font-mono">{selectedEmployee}</p>
                      </div>
                      <button 
                        onClick={() => setSelectedEmployee(null)}
                        className="text-black/30 hover:text-black"
                      >
                        <AlertCircle size={18} />
                      </button>
                    </div>

                    <div className="space-y-4">
                      <h4 className="text-[10px] uppercase tracking-widest font-bold text-black/40">Daily Logs</h4>
                      <div className="space-y-2 max-h-[500px] overflow-y-auto pr-2 custom-scrollbar">
                        {summaries.find(s => s.employeeId === selectedEmployee)?.records.map((record, idx) => (
                          <div key={idx} className="p-3 bg-black/[0.02] rounded-xl border border-black/5 space-y-2">
                            <div className="flex justify-between items-center">
                              <div className="flex items-center gap-2 text-xs font-medium">
                                <Calendar size={12} className="text-black/40" />
                                {record.date}
                              </div>
                              <div className="text-[10px] font-bold text-black/40 bg-black/5 px-2 py-0.5 rounded-full">
                                {record.shiftStart}-{record.shiftEnd}
                              </div>
                            </div>
                            <div className="flex justify-between items-center">
                              <div className="text-[9px] text-black/30 truncate max-w-[150px]">{record.shiftName}</div>
                              <div className="flex gap-1">
                                {record.lateMinutes > 0 && (
                                  <span className="text-[10px] font-bold text-red-500 uppercase">Late</span>
                                )}
                                {record.earlyExitMinutes > 0 && (
                                  <span className="text-[10px] font-bold text-amber-500 uppercase">Early</span>
                                )}
                              </div>
                            </div>
                            <div className="flex justify-between text-[11px]">
                              <div className="space-y-1">
                                <div className="text-black/40 uppercase tracking-tighter">Check In</div>
                                <div className="font-mono font-bold">{record.checkIn || '--:--'}</div>
                              </div>
                              <div className="space-y-1 text-right">
                                <div className="text-black/40 uppercase tracking-tighter">Check Out</div>
                                <div className="font-mono font-bold">{record.checkOut || '--:--'}</div>
                              </div>
                            </div>
                            <div className="pt-2 border-t border-black/5 flex justify-between items-center text-[10px]">
                              <div className="text-black/40">OT: <span className="text-black font-bold">{minutesToHours(calculateOTMinutes(record)).toFixed(2)}</span></div>
                              <div className="flex gap-3">
                                <div className="text-black/40">Late: <span className="text-black font-bold">{isOTShift(record.shiftName) ? '0.00' : minutesToHours(record.lateMinutes).toFixed(2)}</span></div>
                                <div className="text-black/40">Early: <span className="text-black font-bold">{minutesToHours(record.earlyExitMinutes).toFixed(2)}</span></div>
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>

                    <button 
                      onClick={() => setData([])}
                      className="w-full mt-6 py-3 border border-red-100 text-red-600 rounded-2xl text-xs font-semibold hover:bg-red-50 transition-colors"
                    >
                      Clear All Data
                    </button>
                  </motion.div>
                ) : (
                  <div className="bg-black/5 rounded-3xl border border-dashed border-black/10 p-12 flex flex-col items-center justify-center text-center h-[400px]">
                    <Users className="text-black/10 mb-4" size={48} />
                    <p className="text-sm text-black/40 font-medium">Select an employee to view detailed attendance logs</p>
                  </div>
                )}
              </AnimatePresence>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="max-w-7xl mx-auto px-8 py-12 border-t border-black/5 flex justify-between items-center text-[10px] text-black/30 uppercase tracking-widest font-bold">
        <div>© 2024 HR Attendance System</div>
        <div className="flex gap-6">
          <span>Multi-Shift Support</span>
          <span>Excel Powered</span>
        </div>
      </footer>

      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 4px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: transparent;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: rgba(0, 0, 0, 0.1);
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: rgba(0, 0, 0, 0.2);
        }
      `}</style>
    </div>
  );
}
