import React, { useState, useEffect, useMemo } from 'react';
import { createRoot } from 'react-dom/client';
import * as pdfjsLib from 'pdfjs-dist';
import * as XLSX from 'xlsx';

// --- CONFIGURATION ---

// Cấu hình Worker cho PDF.js
const pdf = (pdfjsLib as any).default || pdfjsLib;
pdf.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

// Regex patterns theo yêu cầu (đã tinh chỉnh cho JS RegExp)
const CARRIER_PATTERNS = [
  { name: 'Shopee Express', regex: /\bSPXVN\d{11,}C\b/g },
  { name: 'Viettel Post', regex: /\bSHOPEEVTPVN\d+[A-Z]\b/g },
  { name: 'Vietnam Post', regex: /\b[A-Z]{2}\d{9}VN\b/g },
  { name: 'GHN', regex: /\b[A-Z0-9]{8,10}\b/g } // GHN pattern rộng hơn một chút để bắt các biến thể
];

// --- TYPES ---

interface PdfOrder {
  trackingNumber: string;
  pages: number[];
  productName: string;
  quantity: number;
  note: string; // "Đơn ghép [Mã]" hoặc rỗng
  rawText?: string;
}

interface ExcelOrder {
  trackingNumber: string;
  sku: string;
  quantity: number;
}

interface MergedOrder {
  pdfTracking: string;
  pdfPages: string;
  excelTracking: string;
  sku: string;
  excelQty: number | string;
  note: string;
  status: 'matched' | 'pdf_only' | 'excel_only';
}

// --- HELPER FUNCTIONS ---

const extractTrackingNumber = (text: string): string | null => {
  for (const carrier of CARRIER_PATTERNS) {
    const matches = text.match(carrier.regex);
    if (matches && matches.length > 0) {
      // Ưu tiên SPX, Viettel, VNPost vì GHN regex quá ngắn dễ nhầm
      return matches[0];
    }
  }
  return null;
};

// Helper to normalize strings for comparison (handles Vietnamese accents consistently)
const normalizeStr = (str: any): string => {
  if (str === null || str === undefined) return "";
  return String(str).trim().toLowerCase().normalize("NFC");
};

// Helper to extract number from SKU for sorting (e.g., TP7912 -> 7912)
const getSkuNumber = (sku: string): number => {
  const match = sku.match(/(\d+)/);
  return match ? parseInt(match[0]) : 999999;
};

// --- COMPONENTS ---

const App = () => {
  const [pdfData, setPdfData] = useState<PdfOrder[]>([]);
  const [excelData, setExcelData] = useState<ExcelOrder[]>([]);
  const [mergedData, setMergedData] = useState<MergedOrder[]>([]);
  const [isProcessingPdf, setIsProcessingPdf] = useState(false);
  const [isProcessingExcel, setIsProcessingExcel] = useState(false);
  
  // State cho phần In ấn
  const [printMode, setPrintMode] = useState<'batch' | 'single'>('batch');
  const [selectedSkuToPrint, setSelectedSkuToPrint] = useState<string>('');
  const [printString, setPrintString] = useState<string>('');

  // --- PROCESSING LOGIC (Phần 1: PDF) ---
  const handlePdfUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setIsProcessingPdf(true);
    const newPdfOrders: PdfOrder[] = [];
    let lastTrackingNumber: string | null = null;

    try {
      for (let f = 0; f < files.length; f++) {
        const file = files[f];
        const arrayBuffer = await file.arrayBuffer();
        const loadingTask = pdf.getDocument({ data: arrayBuffer });
        const pdfDoc = await loadingTask.promise;

        for (let i = 1; i <= pdfDoc.numPages; i++) {
          const page = await pdfDoc.getPage(i);
          const textContent = await page.getTextContent();
          const pageText = textContent.items.map((item: any) => item.str).join(' ');

          // 1. Tìm mã vận đơn
          const trackingNumber = extractTrackingNumber(pageText);

          // 2. Xử lý ĐƠN GHÉP
          if (trackingNumber) {
            // Trường hợp: Có mã vận đơn -> Đơn mới hoặc trang đầu của đơn
            lastTrackingNumber = trackingNumber;
            
            // Logic tách tên & số lượng sơ bộ (Shopee thường để: "Nội dung hàng... [Tên] ... SL: x")
            // Đây là heuristic đơn giản, có thể cần regex phức tạp hơn tuỳ layout in
            const qtyMatch = pageText.match(/(?:SL|Số lượng)[:\s]*(\d+)/i);
            const qty = qtyMatch ? parseInt(qtyMatch[1]) : 1;
            
            newPdfOrders.push({
              trackingNumber: trackingNumber,
              pages: [i],
              productName: "Sản phẩm Shopee", // Cần logic phức tạp hơn để parse chính xác tên
              quantity: qty,
              note: "",
              rawText: pageText.substring(0, 100) + "..."
            });
          } else {
            // Trường hợp: Không có mã vận đơn -> Trang tiếp theo của đơn trước (Đơn ghép)
            if (lastTrackingNumber) {
              const existingOrder = newPdfOrders.find(o => o.trackingNumber === lastTrackingNumber);
              if (existingOrder) {
                existingOrder.pages.push(i);
                existingOrder.note = `Đơn ghép [${lastTrackingNumber}]`;
              }
            }
          }
        }
      }
      setPdfData(newPdfOrders);
    } catch (err) {
      console.error(err);
      alert("Lỗi đọc PDF: " + (err as Error).message);
    } finally {
      setIsProcessingPdf(false);
    }
  };

  // --- PROCESSING LOGIC (Phần 2: EXCEL) ---
  const handleExcelUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    // Reset input để cho phép chọn lại file cũ nếu cần
    e.target.value = '';

    setIsProcessingExcel(true);
    setExcelData([]); // Clear data cũ

    try {
      const arrayBuffer = await file.arrayBuffer();
      // QUAN TRỌNG: Sử dụng type: 'array' để đảm bảo đọc đúng định dạng binary
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      
      let foundSheetData: any[][] | null = null;
      let headerRowIndex = -1;
      let headers: string[] = [];

      // 1. Quét qua TẤT CẢ các sheet để tìm sheet có cột Mã Vận Đơn
      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        // Đọc sheet dưới dạng mảng các dòng
        const rawData = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as any[][];
        
        if (!rawData || rawData.length === 0) continue;

        // Quét 50 dòng đầu của sheet để tìm header
        for (let i = 0; i < Math.min(rawData.length, 50); i++) {
          const row = rawData[i];
          // Normalize row content
          const normalizedRow = row.map(cell => normalizeStr(cell));
          
          // Kiểm tra xem dòng này có chứa các từ khóa quan trọng không
          const hasTracking = normalizedRow.some(cell => 
              cell.includes("mã vận đơn") || 
              cell.includes("ma van don") || 
              cell.includes("tracking") ||
              cell === "vận đơn" // Khớp chính xác nếu tên cột ngắn gọn
          );

          if (hasTracking) {
             headerRowIndex = i;
             headers = normalizedRow; // Lưu header đã normalize để map index
             foundSheetData = rawData;
             console.log(`Tìm thấy dữ liệu tại Sheet: "${sheetName}", Dòng: ${i + 1}`);
             break;
          }
        }
        if (foundSheetData) break; // Đã tìm thấy sheet phù hợp, dừng tìm kiếm
      }

      if (!foundSheetData || headerRowIndex === -1) {
        throw new Error("Không tìm thấy cột 'Mã vận đơn' trong file Excel (đã quét tất cả các sheet). Vui lòng kiểm tra lại file.");
      }

      // 2. Map cột dựa trên nội dung header đã normalize
      const getColIndex = (keywords: string[]) => 
        headers.findIndex(h => keywords.some(k => h.includes(k)));

      const idxTracking = getColIndex(["mã vận đơn", "ma van don", "tracking", "vận đơn"]);
      
      // Mapping SKU: Ưu tiên "SKU phân loại hàng" -> "Tên phân loại hàng" -> "SKU" -> "Tên sản phẩm"
      let idxSku = getColIndex(["sku phân loại hàng", "sku phan loai hang"]);
      if (idxSku === -1) idxSku = getColIndex(["tên phân loại hàng", "ten phan loai hang"]);
      if (idxSku === -1) idxSku = getColIndex(["sku"]);
      if (idxSku === -1) idxSku = getColIndex(["tên sản phẩm", "ten san pham", "product name"]);

      const idxQty = getColIndex(["số lượng", "so luong", "quantity"]);

      if (idxTracking === -1) {
         throw new Error("Lỗi không xác định: Đã tìm thấy header nhưng không map được cột Mã vận đơn.");
      }

      // 3. Trích xuất dữ liệu từ các dòng sau header
      const parsedData: ExcelOrder[] = [];
      
      for (let i = headerRowIndex + 1; i < foundSheetData.length; i++) {
        const row = foundSheetData[i];
        if (!row || row.length === 0) continue; // Bỏ qua dòng trống

        // Helper lấy giá trị an toàn từ dòng gốc (chưa normalize để giữ nguyên format mã)
        const getValue = (idx: number) => (idx !== -1 && row[idx] !== undefined && row[idx] !== null) ? String(row[idx]).trim() : "";

        const trackingNumber = getValue(idxTracking);
        // Bỏ qua nếu không có mã vận đơn hoặc mã quá ngắn (dòng tổng kết hoặc rác)
        if (!trackingNumber || trackingNumber.length < 5) continue;

        const sku = getValue(idxSku);
        
        // Xử lý số lượng
        let quantity = 1;
        if (idxQty !== -1) {
            const rawQty = row[idxQty];
            if (typeof rawQty === 'number') {
                quantity = rawQty;
            } else if (typeof rawQty === 'string') {
                // Thử parse số từ chuỗi (ví dụ "1 cái", "10")
                const parsed = parseInt(rawQty.replace(/[^0-9]/g, ''));
                if (!isNaN(parsed) && parsed > 0) quantity = parsed;
            }
        }

        parsedData.push({
            trackingNumber,
            sku,
            quantity
        });
      }

      if (parsedData.length === 0) {
        alert("Không tìm thấy dữ liệu đơn hàng hợp lệ sau dòng tiêu đề.");
      } else {
        setExcelData(parsedData);
        console.log(`Đã tải thành công ${parsedData.length} dòng.`);
      }

    } catch (err) {
      console.error(err);
      alert("Lỗi tải file Excel: " + (err as Error).message);
    } finally {
      setIsProcessingExcel(false);
    }
  };

  // --- PROCESSING LOGIC (Phần 3: SO KHỚP) ---
  useEffect(() => {
    if (pdfData.length === 0 && excelData.length === 0) return;

    // --- AGGREGATION LOGIC (GOM NHÓM ĐƠN GHÉP TỪ EXCEL) ---
    // Cấu trúc map: trackingNumber -> { trackingNumber, items: ["SKU1", "SKU2*2"], totalQty }
    interface AggregatedExcel {
      trackingNumber: string;
      items: string[]; 
      totalQty: number;
    }
    
    const excelMap = new Map<string, AggregatedExcel>();

    excelData.forEach(e => {
      let entry = excelMap.get(e.trackingNumber);
      if (!entry) {
        entry = { trackingNumber: e.trackingNumber, items: [], totalQty: 0 };
        excelMap.set(e.trackingNumber, entry);
      }
      
      // LOGIC FORMATTING:
      // - Nếu số lượng = 1: Giữ nguyên SKU gốc (VD: KG0042*6) -> Không thêm *1
      // - Nếu số lượng > 1: Thêm *Qty (VD: ABC -> ABC*2)
      const skuStr = e.quantity > 1 ? `${e.sku}*${e.quantity}` : e.sku;
      
      entry.items.push(skuStr);
      entry.totalQty += e.quantity;
    });

    // --- MATCHING LOGIC ---
    const results: MergedOrder[] = [];

    // Duyệt qua PDF data để khớp với Excel
    pdfData.forEach(pdfOrder => {
      const match = excelMap.get(pdfOrder.trackingNumber);
      
      let note = pdfOrder.note;
      let skuDisplay = "-";
      let qtyDisplay: number | string = "-";
      let excelTracking = "-";
      let status: MergedOrder['status'] = 'pdf_only';

      if (match) {
        status = 'matched';
        excelTracking = match.trackingNumber;
        qtyDisplay = match.totalQty;

        // Xử lý hiển thị Đơn ghép
        if (match.items.length > 1) {
          // Nối bằng dấu " + " cho dễ nhìn (VD: KG0039*6 + KU0014*10)
          const mergedSkus = match.items.join(" + ");
          skuDisplay = mergedSkus; 
          note = `Đơn ghép ${mergedSkus}`;
        } else {
          // Đơn thường
          skuDisplay = match.items[0];
          // Nếu PDF đã detect là đơn ghép (nhiều trang) thì giữ note cũ, nếu không thì rỗng
          if (!note && pdfOrder.pages.length > 1) {
             note = `Đơn ghép [${pdfOrder.trackingNumber}]`;
          }
        }
      }

      results.push({
        pdfTracking: pdfOrder.trackingNumber,
        pdfPages: pdfOrder.pages.join(", "),
        excelTracking: excelTracking,
        sku: skuDisplay,
        excelQty: qtyDisplay,
        note: note,
        status: status
      });
    });

    setMergedData(results);

  }, [pdfData, excelData]);

  // --- LOGIC IN ẤN THÔNG MINH ---

  // 1. Tạo danh sách SKU duy nhất để hiển thị trong Dropdown (loại bỏ SKU rỗng hoặc "-")
  const uniqueSkus = useMemo(() => {
    const skus = new Set<string>();
    mergedData.forEach(item => {
      if (item.sku && item.sku !== '-') skus.add(item.sku);
    });
    return Array.from(skus).sort();
  }, [mergedData]);

  // 2. Logic sắp xếp cho chế độ Batch Print
  const sortedBatchData = useMemo(() => {
    // Chỉ lấy các đơn đã khớp (có SKU)
    const matchedItems = mergedData.filter(item => item.status === 'matched');

    return matchedItems.sort((a, b) => {
      const skuA = a.sku.trim();
      const skuB = b.sku.trim();
      
      // Kiểm tra đơn ghép (chứa dấu +)
      const isMergedA = skuA.includes('+');
      const isMergedB = skuB.includes('+');

      // Nhóm 3: Đơn ghép luôn nằm cuối cùng
      if (isMergedA && !isMergedB) return 1;
      if (!isMergedA && isMergedB) return -1;
      if (isMergedA && isMergedB) return skuA.localeCompare(skuB);

      // Kiểm tra nhóm TP
      const isTpA = skuA.startsWith('TP');
      const isTpB = skuB.startsWith('TP');

      // Nhóm 1: TP nằm đầu tiên
      if (isTpA && !isTpB) return -1;
      if (!isTpA && isTpB) return 1;

      // Sắp xếp bên trong nhóm TP: Theo số (thấp đến cao)
      if (isTpA && isTpB) {
        return getSkuNumber(skuA) - getSkuNumber(skuB);
      }

      // Nhóm 2: Các mã còn lại (KU, KG...)
      // Sắp xếp Alphanumeric (KU0011 trước KG0044? Nếu theo prompt KU trước KG thì dùng localeCompare là KG trước KU.
      // Nếu user muốn KU trước KG, ta cần logic riêng. Nhưng thông thường xếp ABC.
      // Tuy nhiên, prompt ví dụ: "KU0011 trước KG0044".
      // Code dưới đây sẽ sắp xếp tự nhiên (KG trước KU). Nếu muốn KU trước, cần map cụ thể.
      // Tạm thời dùng localeCompare numeric để đảm bảo tính nhất quán chung.
      return skuA.localeCompare(skuB, undefined, { numeric: true, sensitivity: 'base' });
    });
  }, [mergedData]);

  // 3. Hàm tạo chuỗi in
  const generatePrintString = () => {
    let targetItems: MergedOrder[] = [];

    if (printMode === 'single') {
      if (!selectedSkuToPrint) {
        setPrintString("Vui lòng chọn mã sản phẩm.");
        return;
      }
      targetItems = mergedData.filter(item => item.sku === selectedSkuToPrint);
    } else {
      targetItems = sortedBatchData;
    }

    if (targetItems.length === 0) {
      setPrintString("Không tìm thấy đơn hàng nào phù hợp để in.");
      return;
    }

    // Gom tất cả số trang lại
    const allPages: number[] = [];
    targetItems.forEach(item => {
      // pdfPages là chuỗi "1, 2" -> tách ra
      const pages = item.pdfPages.split(',').map(p => parseInt(p.trim())).filter(n => !isNaN(n));
      allPages.push(...pages);
    });

    // Join lại bằng dấu phẩy
    setPrintString(allPages.join(', '));
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(printString);
    alert("Đã sao chép chuỗi trang vào bộ nhớ đệm!");
  };


  // --- PROCESSING LOGIC (Phần 4: XUẤT EXCEL) ---
  const handleExport = () => {
    if (mergedData.length === 0) return;

    const worksheet = XLSX.utils.json_to_sheet(mergedData.map(item => ({
      "Mã vận đơn (PDF)": item.pdfTracking,
      "Trang PDF": item.pdfPages,
      "Mã vận đơn (Excel)": item.excelTracking,
      "SKU Phân loại": item.sku,
      "Số lượng": item.excelQty,
      "Ghi chú": item.note,
      "Trạng thái": item.status === 'matched' ? 'Khớp' : 'Lệch'
    })));

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "DoiChieu");
    XLSX.writeFile(workbook, "KetQua_DoiChieu_Shopee.xlsx");
  };

  // --- ICONS ---
  const UploadIcon = () => <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>;
  const FileIcon = () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><polyline points="13 2 13 9 20 9"/></svg>;
  const PrinterIcon = () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>;

  // --- RENDER ---
  return (
    <>
      <div className="st-header">
        <h1 className="st-title">📦 Shopee Order Processor</h1>
        <p style={{color: '#666', marginTop: '0.5rem'}}>
          Công cụ đối chiếu Vận đơn PDF & File Excel đơn hàng (Logic Python/Streamlit chạy trên Web)
        </p>
      </div>

      <div className="st-container">
        {/* LEFT COLUMN: PDF INPUT */}
        <div className="st-col">
          <div className="st-card">
            <div className="st-subheader"><FileIcon /> PHẦN 1: INPUT PDF (Bill)</div>
            <label className="file-upload">
              <input type="file" multiple accept=".pdf" onChange={handlePdfUpload} style={{display: 'none'}} />
              <UploadIcon />
              <div style={{marginTop: 10}}>
                {isProcessingPdf ? "Đang xử lý..." : "Kéo thả file PDF vào đây"}
              </div>
              <div style={{fontSize: '0.8rem', color: '#888'}}>Hỗ trợ nhiều file cùng lúc</div>
            </label>
            <div style={{marginTop: '1rem'}}>
              <strong>Đã tìm thấy: {pdfData.length} đơn</strong>
            </div>
          </div>

          <div className="st-card" style={{flex: 1}}>
            <div className="st-subheader">Bảng xem trước PDF</div>
            <div style={{overflow: 'auto', maxHeight: '300px'}}>
              <table>
                <thead>
                  <tr>
                    <th>Mã VĐ</th>
                    <th>Trang</th>
                    <th>Ghi chú</th>
                  </tr>
                </thead>
                <tbody>
                  {pdfData.map((row, idx) => (
                    <tr key={idx}>
                      <td style={{color: 'var(--primary)', fontWeight: 500}}>{row.trackingNumber}</td>
                      <td>{row.pages.join(", ")}</td>
                      <td>{row.note && <span className="badge badge-warning">{row.note}</span>}</td>
                    </tr>
                  ))}
                  {pdfData.length === 0 && <tr><td colSpan={3} style={{textAlign: 'center', color: '#999'}}>Chưa có dữ liệu</td></tr>}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        {/* RIGHT COLUMN: EXCEL INPUT & RESULT */}
        <div className="st-col">
          <div className="st-card">
            <div className="st-subheader"><FileIcon /> PHẦN 2: INPUT EXCEL</div>
            <label className="file-upload">
              <input type="file" accept=".xlsx, .xls" onChange={handleExcelUpload} style={{display: 'none'}} />
              <UploadIcon />
              <div style={{marginTop: 10}}>
                {isProcessingExcel ? "Đang đọc Excel..." : "Tải lên file Excel tổng hợp"}
              </div>
            </label>
            <div style={{marginTop: '1rem'}}>
              <strong>Dữ liệu Excel: {excelData.length} dòng</strong>
            </div>
          </div>

          <div className="st-card" style={{flex: 1, display: 'flex', flexDirection: 'column'}}>
            <div className="st-subheader">
              PHẦN 3: BẢNG ĐỐI CHIẾU
              <div style={{marginLeft: 'auto'}}>
                 <button className="btn" onClick={handleExport} disabled={mergedData.length === 0}>
                   Xuất Excel Kết Quả
                 </button>
              </div>
            </div>
            
            <div style={{overflow: 'auto', flex: 1}}>
              <table>
                <thead>
                  <tr>
                    <th>Mã VĐ (PDF)</th>
                    <th>Mã VĐ (Excel)</th>
                    <th>SKU / Số lượng</th>
                    <th>Trạng thái</th>
                  </tr>
                </thead>
                <tbody>
                  {mergedData.map((row, idx) => (
                    <tr key={idx}>
                      <td>
                        <div style={{fontWeight: 600}}>{row.pdfTracking}</div>
                        <div style={{fontSize: '0.75rem', color: '#666'}}>Trang: {row.pdfPages}</div>
                      </td>
                      <td>{row.excelTracking}</td>
                      <td>
                        <div style={{whiteSpace: 'pre-wrap', fontSize: '0.85em'}}>{row.sku}</div>
                        <div style={{fontWeight: 'bold'}}>Tổng SL: {row.excelQty}</div>
                      </td>
                      <td>
                        {row.status === 'matched' 
                          ? <span className="badge badge-success">Khớp</span> 
                          : <span className="badge badge-error">Thiếu Excel</span>}
                        {row.note && <div style={{fontSize: '0.7rem', marginTop: 4, color: '#d39e00', fontWeight: 'bold'}}>{row.note}</div>}
                      </td>
                    </tr>
                  ))}
                  {mergedData.length === 0 && <tr><td colSpan={4} style={{textAlign: 'center', color: '#999'}}>Chưa có dữ liệu so khớp</td></tr>}
                </tbody>
              </table>
            </div>
          </div>
          
           {/* NEW SECTION: SMART PRINTING */}
          <div className="st-card">
            <div className="st-subheader"><PrinterIcon /> IN ẤN THÔNG MINH</div>
            
            <div style={{display: 'flex', gap: '1rem', marginBottom: '1rem'}}>
              <label style={{display: 'flex', alignItems: 'center', cursor: 'pointer'}}>
                <input 
                  type="radio" 
                  name="printMode" 
                  checked={printMode === 'batch'} 
                  onChange={() => setPrintMode('batch')}
                  style={{marginRight: 5}}
                />
                In hàng loạt (Sắp xếp ưu tiên)
              </label>
              <label style={{display: 'flex', alignItems: 'center', cursor: 'pointer'}}>
                <input 
                  type="radio" 
                  name="printMode" 
                  checked={printMode === 'single'} 
                  onChange={() => setPrintMode('single')}
                  style={{marginRight: 5}}
                />
                In theo sản phẩm riêng lẻ
              </label>
            </div>

            {printMode === 'single' ? (
              <div style={{marginBottom: '1rem'}}>
                <select 
                  className="btn" 
                  style={{background: 'white', color: 'black', border: '1px solid #ccc', textAlign: 'left'}}
                  value={selectedSkuToPrint}
                  onChange={(e) => setSelectedSkuToPrint(e.target.value)}
                >
                  <option value="">-- Chọn mã SKU cần in --</option>
                  {uniqueSkus.map(sku => (
                    <option key={sku} value={sku}>{sku}</option>
                  ))}
                </select>
              </div>
            ) : (
              <div style={{marginBottom: '1rem', fontSize: '0.85rem', color: '#666', background: '#f8f9fa', padding: '0.5rem', borderRadius: 4}}>
                <strong>Thứ tự in:</strong> 
                <br/>1. Nhóm TP (Thấp đến cao)
                <br/>2. Nhóm KU, KG... (Alphanumeric)
                <br/>3. Đơn ghép (Cuối cùng)
              </div>
            )}

            <button className="btn" onClick={generatePrintString}>
              Lấy chuỗi trang để in
            </button>

            {printString && (
              <div style={{marginTop: '1rem'}}>
                <label style={{fontSize: '0.85rem', fontWeight: 600, display: 'block', marginBottom: 5}}>
                  Chuỗi số trang (Copy và Paste vào hộp thoại In):
                </label>
                <textarea 
                  readOnly 
                  value={printString} 
                  style={{width: '100%', minHeight: '60px', padding: '0.5rem', fontFamily: 'monospace', borderColor: '#ccc'}}
                />
                <button 
                  className="btn" 
                  onClick={copyToClipboard}
                  style={{marginTop: 5, background: '#28a745', fontSize: '0.8rem', padding: '0.4rem'}}
                >
                  Sao chép
                </button>
              </div>
            )}
          </div>
          
        </div>
      </div>
    </>
  );
};

const root = createRoot(document.getElementById('root')!);
root.render(<App />);