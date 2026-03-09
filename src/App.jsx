import React, { useState, useRef } from 'react';
import { processExcelFile } from './utils/excelProcessor';
import { exportToExcel } from './utils/excelExporter';

const App = () => {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef(null);

  const handleFile = async (file) => {
    if (!file) return;
    setLoading(true);
    try {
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
    <div style={styles.container}>
      <div style={styles.card}>
        <h1 style={styles.title}>Excel Processor</h1>
        <p style={styles.subtitle}>Upload <code>inputData.xlsx</code> to generate the summary report.</p>
        
        <div 
          onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={onDrop}
          onClick={() => fileInputRef.current.click()}
          style={{ ...styles.dropzone, ...(isDragging ? styles.dropzoneActive : {}) }}
        >
          <div style={styles.icon}>📊</div>
          <div>
            <span style={styles.link}>Click to upload</span> or drag and drop
          </div>
          <div style={styles.hint}>Only .xlsx files supported</div>
          <input 
            type="file" 
            ref={fileInputRef}
            style={{ display: 'none' }} 
            accept=".xlsx" 
            onChange={(e) => handleFile(e.target.files[0])}
          />
        </div>

        {loading && <div style={styles.status}>Processing...</div>}

        {data && !loading && (
          <div style={styles.successContainer}>
            <div style={styles.successBadge}>✓ Successfully processed!</div>
            <button onClick={() => exportToExcel(data)} style={styles.primaryButton}>
              Download output.xlsx
            </button>
            <button onClick={() => setData(null)} style={styles.secondaryButton}>
              Upload another file
            </button>
          </div>
        )}
      </div>
    </div>
  );
};

const styles = {
  container: { height: '100vh', width: '100vw', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#ffffff', fontFamily: 'system-ui, sans-serif' },
  card: { maxWidth: '500px', width: '90%', textAlign: 'center' },
  title: { color: '#1a1a1a', marginBottom: '10px' },
  subtitle: { color: '#666', marginBottom: '30px' },
  dropzone: { border: '2px dashed #d1d1d1', borderRadius: '16px', padding: '40px 20px', backgroundColor: '#fafafa', cursor: 'pointer', transition: 'all 0.2s', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '12px' },
  dropzoneActive: { borderColor: '#007bff', backgroundColor: '#f0f7ff' },
  icon: { fontSize: '40px', color: '#007bff' },
  link: { color: '#007bff', fontWeight: '600' },
  hint: { fontSize: '12px', color: '#999' },
  status: { marginTop: '20px', color: '#666' },
  successContainer: { marginTop: '30px', animation: 'fadeIn 0.5s ease-in' },
  successBadge: { backgroundColor: '#e6f4ea', color: '#1e7e34', padding: '12px', borderRadius: '8px', marginBottom: '20px', fontSize: '14px', fontWeight: '500' },
  primaryButton: { width: '100%', padding: '14px', backgroundColor: '#1a1a1a', color: 'white', border: 'none', borderRadius: '8px', cursor: 'pointer', fontSize: '16px', fontWeight: '600' },
  secondaryButton: { marginTop: '10px', background: 'none', border: 'none', color: '#666', cursor: 'pointer', fontSize: '14px', textDecoration: 'underline' }
};

export default App;
