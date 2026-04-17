import React, { useState, useEffect } from 'react';

const columnAliases = {
  revenue: ['charge_amount', 'billed_amount', 'amount', 'total_charge', 'revenue', 'charge'],
  date: ['dos', 'service_date', 'bill_date', 'date'],
  status: ['status', 'claim_status', 'payment_status'],
  payer: ['payer', 'insurance', 'payer_name', 'ins_name'],
  provider: ['provider', 'doctor', 'physician', 'rendering'],
  cpt: ['cpt', 'procedure_code', 'code']
};

export default function MedicalBillingPPT() {
  const [step, setStep] = useState(1);
  const [file, setFile] = useState(null);
  const [fileStats, setFileStats] = useState(null);
  const [dataHeaders, setDataHeaders] = useState([]);
  const [mappedColumns, setMappedColumns] = useState({
    revenue: '', date: '', status: '', payer: '', provider: '', cpt: ''
  });
  const [error, setError] = useState(null);
  const [isGenerating, setIsGenerating] = useState(false);
  const [progress, setProgress] = useState(0);
  const [scriptsLoaded, setScriptsLoaded] = useState({ papa: false, xlsx: false, pptx: false });

  const [selectedSlides, setSelectedSlides] = useState([
    'Cover', 'Executive Summary', 'Revenue Overview', 'Claims Analysis',
    'Payer Mix', 'Denial Trends', 'Collection Rate', 'Monthly Trends', 'Recommendations'
  ]);

  useEffect(() => {
    const loadScript = (id, src, key) => {
      if (document.getElementById(id)) {
          setScriptsLoaded(prev => ({ ...prev, [key]: true }));
          return;
      }
      const script = document.createElement('script');
      script.id = id;
      script.src = src;
      script.onload = () => setScriptsLoaded(prev => ({ ...prev, [key]: true }));
      document.body.appendChild(script);
    };

    loadScript('xlsx-script', '/lib/xlsx.full.min.js', 'xlsx');
    loadScript('papa-script', '/lib/papaparse.min.js', 'papa');
    loadScript('pptx-script', '/lib/pptxgen.bundle.js', 'pptx');

    const saved = localStorage.getItem('ppt_mapping_profile');
    if (saved) {
      try {
        setMappedColumns(JSON.parse(saved));
      } catch (e) {
        console.error("Failed to parse saved mapping:", e);
      }
    }
  }, []);

  const loadSampleData = () => {
    const csvContent = `revenue,service_date,status,payer_name,doctor,cpt
1520.00,2026-04-01,Paid,BCBS,Dr. Smith,99213
2100.50,2026-04-02,Denied,Medicare,Dr. Adams,99214
755.25,2026-04-03,Pending,Aetna,Dr. Smith,99212
4200.00,2026-04-04,Paid,Cigna,Dr. Clark,99215
1250.00,2026-04-05,Paid,Blue Shield,Dr. Adams,99213
3500.00,2026-04-06,Denied,Medicare,Dr. Smith,99204
950.00,2026-04-07,Paid,UnitedHealth,Dr. Clark,99213
2100.00,2026-04-08,Paid,Aetna,Dr. Adams,99214`;
    const blob = new Blob([csvContent], { type: 'text/csv' });
    const sampleFile = new File([blob], "sample_medical_billing.csv", { type: 'text/csv' });
    
    // Simulate FileList
    const dataTransfer = new DataTransfer();
    dataTransfer.items.add(sampleFile);
    handleDrop({ 
      dataTransfer: dataTransfer, 
      preventDefault: () => {}, 
      stopPropagation: () => {} 
    });
  };

  const handleDrop = async (e) => {
    if (e.preventDefault) e.preventDefault();
    setError(null);
    if (!scriptsLoaded.papa || !scriptsLoaded.xlsx || !scriptsLoaded.pptx) {
      setError("Libraries still loading. Please try again in a few seconds.");
      return;
    }
    const droppedFile = e.dataTransfer ? e.dataTransfer.files[0] : (e.target.files ? e.target.files[0] : null);
    if (!droppedFile) return;

    const ext = droppedFile.name.split('.').pop().toLowerCase();
    if (!['csv', 'xlsx', 'xls'].includes(ext)) {
      setError("Invalid file type. Please upload CSV, XLSX, or XLS.");
      return;
    }

    setFile(droppedFile);

    try {
      let headers = [];
      if (ext === 'csv') {
        headers = await new Promise((resolve) => {
          window.Papa.parse(droppedFile, {
            preview: 1,
            header: false,
            complete: (r) => resolve(r.data[0] || [])
          });
        });
      } else {
        headers = await new Promise((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = (e) => {
            try {
              const data = new Uint8Array(e.target.result);
              const workbook = window.XLSX.read(data, { type: 'array', sheetRows: 1 });
              const sheet = workbook.Sheets[workbook.SheetNames[0]];
              const json = window.XLSX.utils.sheet_to_json(sheet, { header: 1 });
              resolve(json[0] || []);
            } catch (err) {
              reject(err);
            }
          };
          reader.onerror = () => reject(new Error("XLSX Read Error"));
          reader.readAsArrayBuffer(droppedFile);
        });
      }

      if (!headers || headers.length === 0) {
        setError("Could not read columns from the file.");
        return;
      }

      const headersStr = headers.map(h => String(h));
      setDataHeaders(headersStr);

      let newMapping = { ...mappedColumns };
      Object.keys(columnAliases).forEach(key => {
        const matchingHeader = headersStr.find(h => {
          const lowerH = h.toLowerCase().trim();
          return columnAliases[key].find(alias => lowerH.includes(alias) || lowerH === alias);
        });
        if (matchingHeader !== undefined) {
          newMapping[key] = matchingHeader;
        }
      });
      setMappedColumns(newMapping);

      setFileStats({
        name: droppedFile.name,
        size: (droppedFile.size / 1024 / 1024).toFixed(2) + " MB",
        type: ext
      });
      setStep(2);
    } catch (err) {
      setError("Failed to parse file. " + err.message);
    }
  };

  const processData = () => {
    return new Promise((resolve, reject) => {
      let stats = {
        totalRevenue: 0,
        totalRows: 0,
        paidCount: 0,
        deniedCount: 0,
        pendingCount: 0,
        payerMap: {},
        statusMap: {},
        monthlyMap: {}
      };

      const { revenue, date, status, payer } = mappedColumns;

      const processRow = (row) => {
        stats.totalRows++;
        let revVal = 0;
        if (row[revenue]) {
          revVal = parseFloat(String(row[revenue]).replace(/[^0-9.-]+/g, ""));
          if (!isNaN(revVal)) stats.totalRevenue += revVal;
        }

        const statVal = (row[status] || 'Unknown').toString().trim();
        const lowerStat = statVal.toLowerCase();
        stats.statusMap[statVal] = (stats.statusMap[statVal] || 0) + 1;
        if (lowerStat.includes('paid')) stats.paidCount++;
        else if (lowerStat.includes('deni')) stats.deniedCount++;
        else stats.pendingCount++;

        const payerVal = (row[payer] || 'Unknown').toString().trim();
        stats.payerMap[payerVal] = (stats.payerMap[payerVal] || 0) + revVal;

        if (row[date]) {
          let d = new Date(row[date]);
          if (!isNaN(d.getTime())) {
            let m = d.getMonth() + 1;
            let ym = `${d.getFullYear()}-${m < 10 ? '0' + m : m}`;
            stats.monthlyMap[ym] = (stats.monthlyMap[ym] || 0) + revVal;
          }
        }
      };

      const computeFinal = () => {
        let finalStats = {
          totalRevenue: stats.totalRevenue,
          totalRows: stats.totalRows,
          avgClaim: stats.totalRows ? stats.totalRevenue / stats.totalRows : 0,
          collectionRate: stats.totalRows ? (stats.paidCount / stats.totalRows) * 100 : 0,
          denialRate: stats.totalRows ? (stats.deniedCount / stats.totalRows) * 100 : 0,
          pendingRate: stats.totalRows ? (stats.pendingCount / stats.totalRows) * 100 : 0,
          topPayers: Object.entries(stats.payerMap).sort((a, b) => b[1] - a[1]).slice(0, 5),
          statusBreakdown: stats.statusMap,
          monthlyTrend: Object.entries(stats.monthlyMap).sort((a, b) => a[0].localeCompare(b[0]))
        };
        resolve(finalStats);
      };

      const ext = fileStats.type;
      if (ext === 'csv') {
        window.Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          chunkSize: 1024 * 1024 * 2, // 2MB chunks
          chunk: (results, parser) => {
            results.data.forEach(processRow);
            // Optionally update progress here if we know file size
          },
          complete: computeFinal,
          error: (err) => {
            console.error("PapaParse error:", err);
            reject(err);
          }
        });
      } else {
        const reader = new FileReader();
        reader.onload = (e) => {
          try {
            const data = new Uint8Array(e.target.result);
            const workbook = window.XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const json = window.XLSX.utils.sheet_to_json(sheet);
            json.forEach(processRow);
            computeFinal();
          } catch (err) {
            reject(err);
          }
        };
        reader.onerror = () => reject(new Error("File read error"));
        reader.readAsArrayBuffer(file);
      }
    });
  };

  const handleGenerate = async () => {
    setIsGenerating(true);
    setProgress(10);
    try {
      localStorage.setItem('ppt_mapping_profile', JSON.stringify(mappedColumns));

      setProgress(40);
      const data = await processData();
      setProgress(60);

      const prs = new window.PptxGenJS();
      prs.layout = 'LAYOUT_16x9';
      prs.defineSlideMaster({
        title: "MAIN",
        background: { color: "0A192F" },
        objects: [
          { text: { text: "Medical Billing Performance Report", options: { x: 0.5, y: 0.2, w: 9, h: 0.5, color: "CCD6F6", fontSize: 12, fontFace: 'Arial' } } },
          { line: { x: 0.5, y: 0.7, w: 9, h: 0, line: { color: "3B82F6", width: 1.5 } } }
        ]
      });

      if (selectedSlides.includes('Cover')) {
        let slide = prs.addSlide();
        slide.background = { color: "0A192F" };
        slide.addText("Medical Billing & Claims Report", { x: 1, y: 2.5, w: 8, h: 1, fontSize: 36, color: "3B82F6", bold: true });
        slide.addText(`Generated: ${new Date().toLocaleDateString()}`, { x: 1, y: 3.5, w: 8, h: 0.5, fontSize: 18, color: "CCD6F6" });
        slide.addText(`Total Claims Processed: ${data.totalRows.toLocaleString()}`, { x: 1, y: 4, w: 8, h: 0.5, fontSize: 14, color: "8892B0" });
      }

      if (selectedSlides.includes('Executive Summary') || selectedSlides.includes('Revenue Overview')) {
        let slide = prs.addSlide({ masterName: "MAIN" });
        slide.addText("Executive Summary", { x: 0.5, y: 0.8, w: 8, h: 0.5, fontSize: 24, color: "FFFFFF", bold: true });

        slide.addText(`Total Revenue\n$${(data.totalRevenue / 1000000).toFixed(2)}M`, { x: 0.5, y: 1.6, w: 2, h: 1.2, fill: "112240", color: "10B981", fontSize: 20, align: "center", bold: true });
        slide.addText(`Avg Claim\n$${data.avgClaim.toFixed(2)}`, { x: 2.8, y: 1.6, w: 2, h: 1.2, fill: "112240", color: "3B82F6", fontSize: 20, align: "center", bold: true });
        slide.addText(`Collection Rate\n${data.collectionRate.toFixed(1)}%`, { x: 5.1, y: 1.6, w: 2, h: 1.2, fill: "112240", color: "10B981", fontSize: 20, align: "center", bold: true });
        slide.addText(`Denial Rate\n${data.denialRate.toFixed(1)}%`, { x: 7.4, y: 1.6, w: 2, h: 1.2, fill: "112240", color: "EF4444", fontSize: 20, align: "center", bold: true });

        slide.addText("Key Diagnostics:", { x: 0.5, y: 3.2, w: 9, h: 0.5, color: "FFFFFF", fontSize: 16, bold: true });
        let bullets = [
          `Revenue performance driven by ${data.totalRows.toLocaleString()} claims.`,
          `Claim processing efficiency maintains a ${data.collectionRate.toFixed(1)}% collection rate.`,
          `Key risk areas highlighted by ${data.denialRate.toFixed(1)}% denial and ${data.pendingRate.toFixed(1)}% pending rates.`
        ];
        slide.addText(bullets.join('\n'), { x: 0.5, y: 3.8, w: 9, h: 1.5, color: "CCD6F6", fontSize: 14, bullet: true });
      }

      if (selectedSlides.includes('Payer Mix')) {
        let slide = prs.addSlide({ masterName: "MAIN" });
        slide.addText("Top Payers by Revenue", { x: 0.5, y: 0.8, w: 8, h: 0.5, fontSize: 24, color: "FFFFFF", bold: true });
        if (data.topPayers.length > 0) {
          let chartData = [{ name: "Revenue", labels: data.topPayers.map(t => t[0].substring(0, 20)), values: data.topPayers.map(t => t[1]) }];
          slide.addChart(prs.ChartType.bar, chartData, { x: 0.5, y: 1.5, w: 8, h: 3.5, barDir: "col", showValue: true, chartColors: ["3B82F6"], dataLabelColor: "FFFFFF", dataLabelFormatCode: "$#,##0" });
        } else {
          slide.addText("No payer data available", { x: 0.5, y: 2, w: 8, h: 1, color: "8892B0" });
        }
      }

      if (selectedSlides.includes('Monthly Trends') || selectedSlides.includes('Denial Trends')) {
        let slide = prs.addSlide({ masterName: "MAIN" });
        slide.addText("Monthly Revenue Trends", { x: 0.5, y: 0.8, w: 8, h: 0.5, fontSize: 24, color: "FFFFFF", bold: true });
        if (data.monthlyTrend.length > 0) {
          let chartData = [{ name: "Revenue", labels: data.monthlyTrend.map(t => t[0]), values: data.monthlyTrend.map(t => t[1]) }];
          slide.addChart(prs.ChartType.line, chartData, { x: 0.5, y: 1.5, w: 8, h: 3.5, showLegend: false, chartColors: ["10B981"], dataLabelColor: "FFFFFF", lineDataSymbol: "circle" });
        } else {
          slide.addText("No date data available", { x: 0.5, y: 2, w: 8, h: 1, color: "8892B0" });
        }
      }

      if (selectedSlides.includes('Claims Analysis') || selectedSlides.includes('Collection Rate')) {
        let slide = prs.addSlide({ masterName: "MAIN" });
        slide.addText("Claims Status Breakdown", { x: 0.5, y: 0.8, w: 8, h: 0.5, fontSize: 24, color: "FFFFFF", bold: true });
        let keys = Object.keys(data.statusBreakdown);
        if (keys.length > 0) {
          let chartData = [{ name: "Status", labels: keys.map(k => k.substring(0, 20)), values: keys.map(k => data.statusBreakdown[k]) }];
          slide.addChart(prs.ChartType.doughnut, chartData, { x: 0.5, y: 1.5, w: 8, h: 3.5, showLegend: true, legendColor: "FFFFFF", legendPos: "r" });
        } else {
          slide.addText("No status data available", { x: 0.5, y: 2, w: 8, h: 1, color: "8892B0" });
        }
      }

      if (selectedSlides.includes('Recommendations')) {
        let slide = prs.addSlide({ masterName: "MAIN" });
        slide.addText("Recommendations & Next Steps", { x: 0.5, y: 0.8, w: 8, h: 0.5, fontSize: 24, color: "FFFFFF", bold: true });
        let recs = [
          `Target denial reduction campaigns focusing on the top ${data.denialRate.toFixed(1)}% of failure reasons.`,
          `Accelerate pending claims specifically older than 30 days to improve cash flow.`,
          `Re-evaluate payer contracts with ${data.topPayers.length > 0 ? data.topPayers[0][0] : 'top payers'} to ensure competitive billing rates.`
        ];
        slide.addText(recs.join('\n'), { x: 0.5, y: 1.8, w: 8, h: 2.5, color: "CCD6F6", fontSize: 18, bullet: true });
      }

      setProgress(85);
      
      // Using manual blob download for better reliability on localhost and to ensure filename extension
      const blob = await prs.write({ outputType: "blob" });
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.style.display = "none";
      a.href = url;
      a.download = "Medical_Billing_Report.pptx";
      document.body.appendChild(a);
      a.click();
      
      // Cleanup
      setTimeout(() => {
        window.URL.revokeObjectURL(url);
        document.body.removeChild(a);
      }, 100);

      setProgress(100);
      setStep(4);
    } catch (err) {
      setError("Error building PPT: " + err.message);
    } finally {
      setIsGenerating(false);
    }
  };

  const allSlides = [
    'Cover', 'Executive Summary', 'Revenue Overview', 'Claims Analysis',
    'Payer Mix', 'Denial Trends', 'Collection Rate', 'Monthly Trends', 'Recommendations'
  ];

  return (
    <div className="ppt-app-container">
      <style>{`
        :root {
          --bg-deep: #0F172A;
          --bg-surface: #1E293B;
          --primary: #38BDF8;
          --secondary: #94A3B8;
          --accent: #818CF8;
          --success: #34D399;
          --danger: #F87171;
          --text-main: #F1F5F9;
          --text-muted: #94A3B8;
          --glass: rgba(30, 41, 59, 0.7);
        }
        .ppt-app-container {
          min-height: 100vh;
          background-color: var(--bg-deep);
          background-image: radial-gradient(circle at top right, rgba(56, 189, 248, 0.05), transparent),
                            radial-gradient(circle at bottom left, rgba(129, 140, 248, 0.05), transparent);
          color: var(--text-main);
          font-family: 'Outfit', 'Inter', system-ui, sans-serif;
          display: flex;
          flex-direction: column;
          align-items: center;
          padding: 3rem 1.5rem;
        }
        .header {
          text-align: center;
          margin-bottom: 3rem;
          animation: fadeInDown 0.8s ease-out;
        }
        @keyframes fadeInDown {
          from { opacity: 0; transform: translateY(-20px); }
          to { opacity: 1; transform: translateY(0); }
        }
        .header h1 { 
          background: linear-gradient(135deg, #fff 0%, var(--primary) 100%);
          -webkit-background-clip: text;
          -webkit-text-fill-color: transparent;
          font-size: 2.8rem; 
          margin-bottom: 0.75rem;
          font-weight: 800;
          letter-spacing: -0.02em;
        }
        .header p { color: var(--text-muted); font-size: 1.1rem; }
        .card {
          background-color: var(--bg-surface);
          backdrop-filter: blur(12px);
          border: 1px solid rgba(255, 255, 255, 0.08);
          border-radius: 24px;
          padding: 3rem;
          width: 100%;
          max-width: 800px;
          box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5);
          position: relative;
          overflow: hidden;
        }
        .card::before {
          content: "";
          position: absolute;
          top: 0; left: 0; right: 0; height: 1px;
          background: linear-gradient(90deg, transparent, var(--primary), transparent);
          opacity: 0.5;
        }
        .dropzone {
          border: 2px dashed rgba(56, 189, 248, 0.3);
          border-radius: 20px;
          padding: 4rem 2rem;
          text-align: center;
          background: rgba(56, 189, 248, 0.02);
          cursor: pointer;
          transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
          position: relative;
        }
        .dropzone:hover {
          background: rgba(56, 189, 248, 0.06);
          border-color: var(--primary);
          transform: translateY(-2px);
          box-shadow: 0 10px 20px -5px rgba(56, 189, 248, 0.1);
        }
        .btn {
          background: linear-gradient(135deg, var(--primary) 0%, #0EA5E9 100%);
          color: #fff;
          border: none;
          padding: 0.8rem 2rem;
          border-radius: 12px;
          font-size: 1rem;
          cursor: pointer;
          font-weight: 600;
          transition: all 0.3s ease;
          box-shadow: 0 4px 12px rgba(56, 189, 248, 0.2);
        }
        .btn:hover { 
          transform: translateY(-1px);
          box-shadow: 0 6px 16px rgba(56, 189, 248, 0.3);
          filter: brightness(1.1);
        }
        .btn:disabled { 
          background: var(--bg-deep); 
          color: var(--text-muted); 
          cursor: not-allowed; 
          box-shadow: none;
          border: 1px solid rgba(255, 255, 255, 0.05);
        }
        .btn-outline {
          background: transparent;
          border: 1.5px solid rgba(56, 189, 248, 0.4);
          color: var(--primary);
        }
        .btn-outline:hover { 
          background: rgba(56, 189, 248, 0.05); 
          border-color: var(--primary);
        }
        .btn-ghost {
          background: transparent;
          color: var(--text-muted);
          border: none;
          font-size: 0.9rem;
          text-decoration: underline;
          cursor: pointer;
        }
        .error-box {
          background-color: rgba(248, 113, 113, 0.1);
          border: 1px solid rgba(248, 113, 113, 0.2);
          padding: 1rem 1.5rem;
          margin-bottom: 2rem;
          border-radius: 12px;
          color: #FCA5A5;
          display: flex;
          align-items: center;
          gap: 0.75rem;
        }
        .mapping-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 1.5rem;
          margin-top: 2rem;
        }
        .mapping-item label {
          display: block;
          margin-bottom: 0.6rem;
          font-size: 0.8rem;
          color: var(--text-muted);
          font-weight: 600;
          text-transform: uppercase;
          letter-spacing: 0.05em;
        }
        .mapping-item select {
          width: 100%;
          padding: 0.85rem;
          border-radius: 12px;
          background-color: var(--bg-deep);
          border: 1px solid rgba(255, 255, 255, 0.1);
          color: var(--text-main);
          font-size: 0.95rem;
          transition: all 0.2s;
          appearance: none;
          background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24' fill='none' stroke='%2394A3B8' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpolyline points='6 9 12 15 18 9'%3E%3C/polyline%3E%3C/svg%3E");
          background-repeat: no-repeat;
          background-position: right 0.75rem center;
          background-size: 1rem;
        }
        .mapping-item select:focus {
          outline: none;
          border-color: var(--primary);
          box-shadow: 0 0 0 4px rgba(56, 189, 248, 0.1);
        }
        .mapping-item select.matched {
          border-color: var(--success);
          background-color: rgba(52, 211, 153, 0.03);
          color: var(--success);
        }
        .slide-grid {
          display: grid;
          grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
          gap: 1.25rem;
          margin-top: 2rem;
        }
        .slide-checkbox {
          display: flex;
          align-items: center;
          gap: 1rem;
          cursor: pointer;
          padding: 1rem;
          background: rgba(255, 255, 255, 0.02);
          border: 1px solid rgba(255, 255, 255, 0.05);
          border-radius: 14px;
          transition: all 0.2s;
        }
        .slide-checkbox:hover { 
          background: rgba(255, 255, 255, 0.04);
          border-color: var(--primary);
        }
        .slide-checkbox input {
          accent-color: var(--primary);
          width: 1.3rem;
          height: 1.3rem;
          cursor: pointer;
        }
        .progress-container {
          margin-top: 2.5rem;
          padding: 1.5rem;
          background: rgba(255, 255, 255, 0.02);
          border-radius: 16px;
        }
        .progress-bar-bg {
          width: 100%;
          height: 10px;
          background-color: var(--bg-deep);
          border-radius: 20px;
          overflow: hidden;
          margin-top: 1rem;
        }
        .progress-bar-fill {
          height: 100%;
          background: linear-gradient(90deg, var(--primary), var(--accent));
          transition: width 0.5s cubic-bezier(0.1, 0.8, 0.2, 1);
          position: relative;
        }
        .progress-bar-fill::after {
          content: "";
          position: absolute;
          top: 0; left: 0; right: 0; bottom: 0;
          background: linear-gradient(90deg, transparent, rgba(255,255,255,0.2), transparent);
          animation: shimmer 1.5s infinite;
        }
        @keyframes shimmer {
          0% { transform: translateX(-100%); }
          100% { transform: translateX(100%); }
        }
        .flex-between { display: flex; justify-content: space-between; align-items: center; margin-top: 3rem; gap: 1rem; }
        .stat-badge {
          display: inline-flex;
          align-items: center;
          background: rgba(56, 189, 248, 0.1);
          color: var(--primary);
          padding: 0.4rem 1rem;
          border-radius: 10px;
          font-size: 0.85rem;
          font-weight: 600;
          margin: 0.5rem 0.5rem 0 0;
          border: 1px solid rgba(56, 189, 248, 0.1);
        }
        .step-indicator {
          display: flex;
          gap: 0.5rem;
          margin-bottom: 2rem;
        }
        .step-dot {
          width: 24px;
          height: 4px;
          background: rgba(255, 255, 255, 0.1);
          border-radius: 2px;
        }
        .step-dot.active { background: var(--primary); box-shadow: 0 0 10px rgba(56, 189, 248, 0.4); }
      `}</style>

      <div className="header">
        <h1>Medical Billing PPT Generator</h1>
        <p>100% Offline • No API Calls • Secure Process</p>
      </div>

      <div className="card">
        {error && (
          <div className="error-box">
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <circle cx="12" cy="12" r="10"></circle>
              <line x1="12" y1="8" x2="12" y2="12"></line>
              <line x1="12" y1="16" x2="12.01" y2="16"></line>
            </svg>
            {error}
          </div>
        )}

        <div className="step-indicator">
          <div className={`step-dot ${step >= 1 ? 'active' : ''}`}></div>
          <div className={`step-dot ${step >= 2 ? 'active' : ''}`}></div>
          <div className={`step-dot ${step >= 3 ? 'active' : ''}`}></div>
          <div className={`step-dot ${step >= 4 ? 'active' : ''}`}></div>
        </div>

        {step === 1 && (
          <div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', marginBottom: '2rem' }}>
              <div>
                <h2 style={{ margin: 0, fontSize: '1.8rem', color: '#fff' }}>Upload Dataset</h2>
                <p style={{ color: 'var(--text-muted)', margin: '0.5rem 0 0 0' }}>Select your medical billing file to begin parsing.</p>
              </div>
              <button className="btn btn-ghost" onClick={loadSampleData}>Load demo dataset</button>
            </div>

            <div 
              className="dropzone"
              onDragOver={e => e.preventDefault()}
              onDrop={handleDrop}
              onClick={() => document.getElementById('fileUpload').click()}
            >
              <svg width="64" height="64" viewBox="0 0 24 24" fill="none" stroke="var(--primary)" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ marginBottom: '1.5rem', opacity: 0.8 }}>
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                <polyline points="17 8 12 3 7 8"></polyline>
                <line x1="12" y1="3" x2="12" y2="15"></line>
              </svg>
              <h3 style={{ margin: '0 0 0.5rem 0', fontSize: '1.4rem' }}>Drag & drop your files here</h3>
              <p style={{ color: 'var(--text-muted)', fontSize: '0.95rem' }}>Supports CSV, XLSX, or XLS (Max 700k rows)</p>
              <input id="fileUpload" type="file" style={{ display: 'none' }} accept=".csv,.xlsx,.xls" onChange={handleDrop} />
            </div>

            <div style={{ marginTop: '2.5rem', display: 'flex', justifyContent: 'center', gap: '3rem' }}>
              <div style={{ textAlign: 'center' }}>
                <div style={{ fontSize: '1.2rem', color: 'var(--success)', fontWeight: 'bold' }}>100% Secure</div>
                <div style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>Local processing</div>
              </div>
              <div style={{ textAlign: 'center' }}>
                <div style={{ fontSize: '1.2rem', color: 'var(--primary)', fontWeight: 'bold' }}>No Cloud</div>
                <div style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>Data stays in browser</div>
              </div>
              <div style={{ textAlign: 'center' }}>
                <div style={{ fontSize: '1.2rem', color: 'var(--accent)', fontWeight: 'bold' }}>Offline</div>
                <div style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>Works without internet</div>
              </div>
            </div>

            <div style={{ marginTop: '2rem', textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.8rem', opacity: 0.6 }}>
              Status: {scriptsLoaded.papa && scriptsLoaded.xlsx && scriptsLoaded.pptx ? '✅ Engine Ready' : '⏳ Initializing...'}
            </div>
          </div>
        )}

        {step === 2 && (
          <div>
            <h2 style={{ fontSize: '1.8rem', color: '#fff' }}>Column Mapping</h2>
            <div style={{ display: 'flex', gap: '0.75rem', margin: '1rem 0 1.5rem 0', flexWrap: 'wrap' }}>
              <div className="stat-badge">File: {fileStats?.name}</div>
              <div className="stat-badge">Size: {fileStats?.size}</div>
              <div className="stat-badge">{dataHeaders.length} Columns Detected</div>
            </div>
            
            <p style={{ color: 'var(--text-muted)', fontSize: '1rem', lineHeight: '1.6' }}>
              We've attempted to auto-match your columns. Please verify the following mappings. 
              <span style={{color: 'var(--danger)'}}> *</span> Required fields.
            </p>
            
            <div className="mapping-grid">
              {Object.keys(mappedColumns).map(key => (
                <div key={key} className="mapping-item">
                  <label>
                    {key} {['revenue', 'date', 'status', 'payer'].includes(key) && <span style={{color: 'var(--danger)'}}>*</span>}
                  </label>
                  <select 
                    value={mappedColumns[key]} 
                    onChange={e => setMappedColumns({...mappedColumns, [key]: e.target.value})}
                    className={mappedColumns[key] ? 'matched' : ''}
                  >
                    <option value="">-- Select Column --</option>
                    {dataHeaders.map(h => (
                      <option key={h} value={h}>{h}</option>
                    ))}
                  </select>
                </div>
              ))}
            </div>

            <div className="flex-between">
              <button className="btn btn-outline" onClick={() => setStep(1)}>Back</button>
              <button 
                className="btn" 
                onClick={() => setStep(3)}
                disabled={!mappedColumns.revenue || !mappedColumns.date || !mappedColumns.status || !mappedColumns.payer}
              >
                Continue Setup
              </button>
            </div>
          </div>
        )}

        {step === 3 && (
          <div>
            <h2 style={{ fontSize: '1.8rem', color: '#fff' }}>Slide Selection</h2>
            <p style={{ color: 'var(--text-muted)', fontSize: '1rem' }}>Choose the analysis modules to include in your executive report.</p>
            
            <div className="slide-grid">
              {allSlides.map(slide => (
                <label key={slide} className="slide-checkbox">
                  <input 
                    type="checkbox" 
                    checked={selectedSlides.includes(slide)}
                    onChange={(e) => {
                      if (e.target.checked) setSelectedSlides([...selectedSlides, slide]);
                      else setSelectedSlides(selectedSlides.filter(s => s !== slide));
                    }}
                  />
                  <span style={{ fontWeight: 500 }}>{slide}</span>
                </label>
              ))}
            </div>

            {isGenerating && (
              <div className="progress-container">
                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '0.5rem' }}>
                  <span style={{ color: 'var(--primary)', fontWeight: 600 }}>Processing Report...</span>
                  <span style={{ color: 'var(--text-muted)' }}>{progress}%</span>
                </div>
                <div className="progress-bar-bg">
                  <div className="progress-bar-fill" style={{ width: `${progress}%` }}></div>
                </div>
                <p style={{ fontSize: '0.85rem', color: 'var(--text-muted)', marginTop: '0.75rem', textAlign: 'center' }}>
                  Processing {fileStats?.name} entirely in your browser.
                </p>
              </div>
            )}

            {!isGenerating && (
              <div className="flex-between">
                <button className="btn btn-outline" onClick={() => setStep(2)}>Back</button>
                <div style={{ display: 'flex', gap: '1rem' }}>
                  <button className="btn" onClick={handleGenerate} disabled={selectedSlides.length === 0}>
                    Generate report (.pptx)
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {step === 4 && (
          <div className="text-center" style={{ animation: 'fadeInDown 0.8s ease-out' }}>
            <div style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: '100px', height: '100px', borderRadius: '50%', background: 'rgba(52, 211, 153, 0.1)', marginBottom: '2rem', border: '2px solid rgba(52, 211, 153, 0.2)' }}>
              <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="var(--success)" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round">
                <polyline points="20 6 9 17 4 12"></polyline>
              </svg>
            </div>
            <h2 style={{ fontSize: '2.2rem', color: '#fff', marginBottom: '1rem', fontWeight: 800 }}>Presentation Ready!</h2>
            <p style={{ color: 'var(--text-muted)', fontSize: '1.2rem', marginBottom: '3rem', maxWidth: '500px', margin: '0 auto 3rem auto' }}>
              Your professional medical billing report has been generated and is ready for review.
            </p>
            
            <button className="btn" style={{ padding: '1rem 3rem' }} onClick={() => {
              setStep(1);
              setFile(null);
              setFileStats(null);
              setDataHeaders([]);
              setProgress(0);
            }}>
              Generate Another Report
            </button>
          </div>
        )}

      </div>
    </div>
  );
}
