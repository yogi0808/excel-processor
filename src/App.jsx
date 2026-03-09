import React, { useState, useRef } from 'react';
import { processExcelFile } from './utils/excelProcessor';
import { exportToExcel } from './utils/excelExporter';
import './App.css';

const App = () => {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [reportTitle, setReportTitle] = useState('');
  const fileInputRef = useRef(null);

  const handleFile = async (file) => {
    if (!file) return;
    setLoading(true);
    try {
      // Get the uploaded file name without extension and set it as the default title
      const fileNameOnly = file.name.split('.').slice(0, -1).join('.');
      setReportTitle(fileNameOnly);
      
      const processedData = await processExcelFile(file);
      setData(processedData);
    } catch (err) {
      alert("Error processing file. Please ensure it's a valid Excel file.");
      console.error(err);
    } finally {
      setLoading(false);
    }
  };

  const onDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file?.name.endsWith('.xlsx')) handleFile(file);
    else alert("Please upload a valid .xlsx file");
  };

  return (
    <div className="container">
      <div className="card">
        <h1 className="title">Excel Processor</h1>
        <p className="subtitle">Upload <code>inputData.xlsx</code> to generate the summary report.</p>
        
        <div 
          onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={onDrop}
          onClick={() => fileInputRef.current.click()}
          className={`dropzone ${isDragging ? 'dropzone-active' : ''}`}
        >
          <div className="icon">📊</div>
          <div>
            <span className="link">Click to upload</span> or drag and drop
          </div>
          <div className="hint">Only .xlsx files supported</div>
          <input 
            type="file" 
            ref={fileInputRef}
            style={{ display: 'none' }} 
            accept=".xlsx" 
            onChange={(e) => handleFile(e.target.files[0])}
          />
        </div>

        {loading && <div className="status">Processing...</div>}

        {data && !loading && (
          <div className="success-container">
            <div className="success-badge">✓ Successfully processed!</div>
            
            <div className="input-group">
              <label className="label">Report Title (Excel Header & Filename)</label>
              <input 
                type="text" 
                value={reportTitle} 
                onChange={(e) => setReportTitle(e.target.value)}
                placeholder="Enter report title..."
                className="input"
              />
            </div>

            <button onClick={() => exportToExcel(data, reportTitle)} className="primary-button">
              Download Excel Report
            </button>
            <button onClick={() => setData(null)} className="secondary-button">
              Upload another file
            </button>
          </div>
        )}
      </div>
    </div>
  );
};

export default App;
