import { useState } from 'react';
import JSZip from 'jszip';
import { 
  HelpCircle, 
  FileSpreadsheet, 
  FileStack,
  X, 
  Plus, 
  ShieldCheck, 
  Download, 
  Layers 
} from 'lucide-react';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  DEFAULT_TEXT_HEADERS,
  normalizeMergerKey,
  mergeSpreadsheetFiles,
  buildMergedXlsx,
  buildMergedCsv
} from '../utils/excelMergerHelpers';
import ToolTopBar from '../components/ToolTopBar';
import useEscapeKey from '../utils/useEscapeKey';

const MergerPage = () => {
  const [selectedFiles, setSelectedFiles] = useState([]);
  const [headerRow, setHeaderRow] = useState(1);
  const [outputFormat, setOutputFormat] = useState('xlsx'); // 'xlsx' | 'csv'
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState('Ready');
  const [statusType, setStatusType] = useState('normal'); // 'normal' | 'error' | 'success'
  const [includeSourceFile, setIncludeSourceFile] = useState(true);
  const [autoDetectLongNumbers, setAutoDetectLongNumbers] = useState(true);
  const [textHeaders, setTextHeaders] = useState(DEFAULT_TEXT_HEADERS);
  const [newHeaderInput, setNewHeaderInput] = useState('');
  const [showHelpModal, setShowHelpModal] = useState(false);
  useEscapeKey(showHelpModal, () => setShowHelpModal(false));

  const setStatus = (msg, type = 'normal') => {
    setStatusMsg(msg);
    setStatusType(type);
  };

  const handleAddHeader = (e) => {
    e?.preventDefault();
    const val = newHeaderInput.trim();
    if (!val) return;
    if (!textHeaders.some(h => normalizeMergerKey(h) === normalizeMergerKey(val))) {
      setTextHeaders(prev => [...prev, val]);
    }
    setNewHeaderInput('');
  };

  const handleRemoveHeader = (headerToRemove) => {
    setTextHeaders(prev => prev.filter(h => h !== headerToRemove));
  };

  const handleResetHeaders = () => {
    setTextHeaders(DEFAULT_TEXT_HEADERS);
  };

  const handleFileChange = async (e) => {
    const files = Array.from(e.target.files);
    if (files.length === 0) return;

    setStatus('Processing files...');
    const newFiles = [];

    for (const file of files) {
      const ext = file.name.split('.').pop().toLowerCase();
      
      if (ext === 'zip') {
        try {
          setStatus(`Extracting ${file.name}...`);
          const zip = await JSZip.loadAsync(file);
          const zipFileKeys = Object.keys(zip.files);
          
          for (const key of zipFileKeys) {
            const zipEntry = zip.files[key];
            if (zipEntry.dir) continue;
            if (key.startsWith('__MACOSX/')) continue;
            const entryName = key.split('/').pop();
            if (!entryName || entryName.startsWith('._')) continue;
            
            const entryExt = entryName.split('.').pop().toLowerCase();
            if (['xlsx', 'xls', 'xlsm', 'csv'].includes(entryExt)) {
              const buffer = await zipEntry.async('arraybuffer');
              newFiles.push({
                name: entryName,
                buffer,
                size: zipEntry._data?.uncompressedSize ?? buffer.byteLength
              });
            }
          }
        } catch (err) {
          setStatus(`Error reading ZIP: ${err.message}`, 'error');
        }
      } else if (['xlsx', 'xls', 'xlsm', 'csv'].includes(ext)) {
        newFiles.push({
          name: file.name,
          file,
          size: file.size
        });
      }
    }

    if (newFiles.length > 0) {
      setSelectedFiles((prev) => [...prev, ...newFiles]);
      setStatus(`Added ${newFiles.length} file(s)`, 'success');
    } else {
      setStatus('No valid Excel or CSV files found.', 'error');
    }

    if (e.target) {
      e.target.value = '';
    }
  };

  const removeFile = (index) => {
    setSelectedFiles((prev) => prev.filter((_, idx) => idx !== index));
    setStatus('File removed');
  };

  const clearFiles = () => {
    setSelectedFiles([]);
    setStatus('Files cleared');
  };

  const executeMerge = async () => {
    if (selectedFiles.length === 0) {
      setStatus('Please select at least one file.', 'error');
      return;
    }

    const headerIdx = Number.parseInt(headerRow, 10) - 1; // Convert to 0-indexed
    if (isNaN(headerIdx) || headerIdx < 0) {
      setStatus('Header row must be a positive number.', 'error');
      return;
    }

    setIsProcessing(true);
    setStatus('Merging sheets with streaming memory-safe engine...');

    try {
      const { masterHeaders, rows, totalRows } = await mergeSpreadsheetFiles(selectedFiles, {
        headerRow: headerIdx + 1,
        includeSourceFile,
        textHeaders,
        onProgress: (msg) => setStatus(msg)
      });

      const baseName = selectedFiles[0].name.replace(/\.[^/.]+$/, '');
      let blob;
      let downloadName;
      let detailSuffix = '';

      if (outputFormat === 'csv') {
        const result = await buildMergedCsv(masterHeaders, rows, {
          outputType: 'blob',
          onProgress: (msg) => setStatus(msg)
        });
        blob = result.data instanceof Blob
          ? result.data
          : new Blob([result.data], { type: 'text/csv;charset=utf-8' });
        downloadName = `${baseName}_merged.csv`;
      } else {
        const result = await buildMergedXlsx(masterHeaders, rows, {
          textHeaders,
          autoDetectLongNumbers,
          outputType: 'blob',
          onProgress: (msg) => setStatus(msg)
        });
        blob = result.data instanceof Blob
          ? result.data
          : new Blob([result.data], {
              type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
        downloadName = `${baseName}_merged.xlsx`;
        if (result.sheetCount > 1) {
          detailSuffix = ` across ${result.sheetCount} sheets`;
        }
      }

      setStatus('Downloading merged file...');
      const downloadUrl = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = downloadName;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(downloadUrl), 1500);

      setStatus(
        `Successfully merged ${selectedFiles.length} file(s) (${totalRows.toLocaleString()} total rows${detailSuffix}) with intact 15+ digit text headers!`,
        'success'
      );
    } catch (err) {
      console.error('Merge error details:', err);
      setStatus(`Merge failed: ${err.message}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  const formatSize = (bytes) => {
    if (!bytes) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i];
  };

  return (
    <div style={{ minHeight: '100vh', width: '100%', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Excel Sheet Merger"
        subtitle="Combine multiple Excel, CSV, or ZIP archives into a consolidated master sheet with strict text preservation for IDs."
        icon={FileStack}
        maxWidth="1400px"
        actions={
          <>
            <button
              type="button"
              className="secondary"
              onClick={() => setShowHelpModal(true)}
              style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '6px 11px' }}
            >
              <HelpCircle size={14} /> Guide
            </button>
            <div style={{
              padding: '5px 12px',
              borderRadius: '999px',
              fontSize: '12px',
              fontWeight: 600,
              background: statusType === 'error' ? 'var(--danger-soft)' : statusType === 'success' ? 'var(--accent-soft)' : 'var(--surface-subtle)',
              color: statusType === 'error' ? 'var(--danger-ink)' : statusType === 'success' ? 'var(--accent-glow, var(--accent))' : 'var(--muted)',
              border: '1px solid var(--line)'
            }}>
              {statusMsg}
            </div>
          </>
        }
      />
      <div className="og-page-wrap" style={{ maxWidth: '1400px' }}>

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 420px), 1fr))', gap: '24px', marginBottom: '32px' }}>
        
        {/* Configuration Panel */}
        <div className="card" style={{ padding: '28px', display: 'flex', flexDirection: 'column', gap: '20px', margin: 0 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>1. Ingestion &amp; Alignment Settings</h3>
            <button
              type="button"
              onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.excelMerger)}
              title="Download guided Excel Merger template with 3 sample rows and Instructions_Guide"
              style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '5px 10px', fontSize: '12px', fontWeight: 600, background: 'var(--bg)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '6px', cursor: 'pointer' }}
            >
              <FileSpreadsheet size={13} color="var(--accent)" /> Template (.xlsx)
            </button>
          </div>
          
          {/* File Upload Area */}
          <div style={{ border: '1.5px dashed var(--line)', padding: '28px', borderRadius: '8px', background: 'var(--bg)', textAlign: 'center', position: 'relative' }}>
            <FileSpreadsheet size={36} color="var(--accent)" style={{ margin: '0 auto 10px', opacity: 0.85 }} />
            <strong style={{ display: 'block', marginBottom: '6px', fontSize: '14px' }}>Add Excel, CSV or ZIP Files</strong>
            <span style={{ color: 'var(--muted)', fontSize: '12px' }}>Drag files here or click to browse</span>
            <input 
              type="file" 
              multiple
              accept=".xlsx, .xls, .xlsm, .csv, .zip" 
              onChange={handleFileChange} 
              style={{
                position: 'absolute',
                top: 0,
                left: 0,
                right: 0,
                bottom: 0,
                opacity: 0,
                cursor: 'pointer',
                width: '100%'
              }} 
            />
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
            <div className="form-group">
              <label style={{ fontSize: '12px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>Header Row Number</label>
              <input 
                type="number" 
                min="1" 
                step="1" 
                value={headerRow} 
                onChange={(e) => setHeaderRow(Math.max(1, parseInt(e.target.value) || 1))} 
                style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '13px' }}
              />
            </div>

            <div className="form-group">
              <label style={{ fontSize: '12px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>Output Format</label>
              <select
                value={outputFormat}
                onChange={(e) => setOutputFormat(e.target.value)}
                aria-label="Output Format"
                style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '13px' }}
              >
                <option value="xlsx">Excel (.xlsx)</option>
                <option value="csv">CSV (.csv)</option>
              </select>
            </div>
          </div>

          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '18px' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', cursor: 'pointer', userSelect: 'none' }}>
              <input 
                type="checkbox" 
                checked={includeSourceFile} 
                onChange={(e) => setIncludeSourceFile(e.target.checked)} 
              />
              <span>Include "Source File" Column</span>
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', cursor: 'pointer', userSelect: 'none' }}>
              <input 
                type="checkbox" 
                checked={autoDetectLongNumbers} 
                onChange={(e) => setAutoDetectLongNumbers(e.target.checked)} 
              />
              <span>Auto-protect 12+ digit numbers</span>
            </label>
          </div>

          {/* Text-Preserved Headers Manager */}
          <div style={{ background: 'var(--bg)', border: '1px solid var(--line)', borderRadius: '8px', padding: '14px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', fontWeight: 700 }}>
                <ShieldCheck size={16} color="var(--accent)" />
                <span>Text-Preserved Headers (15+ Digits):</span>
              </div>
              <button 
                type="button" 
                onClick={handleResetHeaders} 
                style={{ background: 'none', border: 'none', color: 'var(--muted)', fontSize: '11px', cursor: 'pointer', textDecoration: 'underline' }}
              >
                Reset Defaults
              </button>
            </div>

            <p style={{ margin: 0, fontSize: '11px', color: 'var(--muted)', lineHeight: '1.4' }}>
              These columns are formatted with Excel Text format (<code>@</code>) and string data types to ensure 15–18 digit transaction IDs and reference numbers are NEVER converted to scientific notation or truncated.
            </p>

            {/* Chips */}
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', maxHeight: '120px', overflowY: 'auto', padding: '2px 0' }}>
              {textHeaders.map((th) => (
                <span 
                  key={th} 
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px',
                    fontSize: '11px',
                    fontWeight: 600,
                    padding: '3px 8px',
                    borderRadius: '4px',
                    background: 'var(--accent-soft)',
                    color: 'var(--accent)',
                    border: '1px solid var(--accent)'
                  }}
                >
                  {th}
                  <button 
                    type="button" 
                    onClick={() => handleRemoveHeader(th)}
                    style={{ background: 'none', border: 'none', color: 'var(--accent)', padding: 0, cursor: 'pointer', display: 'flex' }}
                  >
                    <X size={12} />
                  </button>
                </span>
              ))}
            </div>

            {/* Add Custom Header Input */}
            <form onSubmit={handleAddHeader} style={{ display: 'flex', gap: '6px', marginTop: '4px' }}>
              <input 
                type="text" 
                placeholder="Add column header (e.g. UTR, CHALLAN_NO)..."
                value={newHeaderInput}
                onChange={(e) => setNewHeaderInput(e.target.value)}
                style={{ flex: 1, padding: '5px 8px', fontSize: '11.5px', borderRadius: '4px', border: '1px solid var(--line)', background: 'var(--panel)' }}
              />
              <button 
                type="submit" 
                className="secondary"
                style={{ padding: '5px 10px', fontSize: '11.5px', display: 'flex', alignItems: 'center', gap: '4px' }}
              >
                <Plus size={13} /> Add
              </button>
            </form>
          </div>

          <button 
            onClick={executeMerge} 
            disabled={isProcessing || selectedFiles.length === 0} 
            style={{ 
              width: '100%', 
              padding: '12px', 
              fontSize: '14px', 
              fontWeight: 700, 
              background: 'var(--accent)', 
              color: 'white', 
              border: 'none', 
              borderRadius: '6px', 
              cursor: (isProcessing || selectedFiles.length === 0) ? 'not-allowed' : 'pointer',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              gap: '8px'
            }}
          >
            <Download size={16} />
            {isProcessing ? "Merging Sheets..." : `Merge ${selectedFiles.length} File(s) & Download`}
          </button>
        </div>

        {/* Selected Files List Panel */}
        <div className="card" style={{ padding: '28px', display: 'flex', flexDirection: 'column', gap: '20px', margin: 0 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>2. Queued Files ({selectedFiles.length})</h3>
            {selectedFiles.length > 0 && (
              <button 
                onClick={clearFiles} 
                style={{
                  background: 'none',
                  border: 'none',
                  color: 'var(--danger)',
                  cursor: 'pointer',
                  fontWeight: 600,
                  fontSize: '12.5px',
                  padding: 0
                }}
              >
                Clear All
              </button>
            )}
          </div>

          {selectedFiles.length > 0 ? (
            <div style={{ flex: 1, overflowY: 'auto', maxHeight: '420px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
              {selectedFiles.map((file, idx) => (
                <div 
                  key={idx} 
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    padding: '10px 14px',
                    borderRadius: '6px',
                    background: 'var(--panel)',
                    border: '1px solid var(--line)',
                    fontSize: '12.5px'
                  }}
                >
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '320px' }}>
                    <span style={{ fontWeight: 600, color: 'var(--ink)' }}>📄 {file.name}</span>
                    <small style={{ color: 'var(--muted)', fontSize: '10.5px' }}>{formatSize(file.size)}</small>
                  </div>
                  <button 
                    onClick={() => removeFile(idx)}
                    title="Remove file"
                    style={{
                      background: 'none',
                      border: 'none',
                      color: 'var(--danger)',
                      cursor: 'pointer',
                      fontSize: '16px',
                      fontWeight: 'bold',
                      padding: '2px 6px',
                      borderRadius: '4px'
                    }}
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          ) : (
            <div style={{ display: 'flex', flex: 1, flexDirection: 'column', alignItems: 'center', justifyContent: 'center', border: '1px dashed var(--line)', borderRadius: '8px', padding: '40px', color: 'var(--muted)', fontSize: '13px', gap: '10px' }}>
              <Layers size={40} style={{ opacity: 0.3 }} />
              <span>No files selected. Drag in Excel, CSV, or ZIP files to begin merging.</span>
            </div>
          )}
        </div>
      </div>

      {/* Extraction Logic & Guide Modal */}
      {showHelpModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.6)',
          zIndex: 1000,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '12px',
            width: '600px',
            maxWidth: '90vw',
            maxHeight: '85vh',
            display: 'flex',
            flexDirection: 'column',
            boxShadow: '0 20px 40px rgba(0,0,0,0.3)',
            overflow: 'hidden'
          }}>
            <div style={{ padding: '16px 20px', borderBottom: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <ShieldCheck size={20} color="var(--accent)" />
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>Excel Sheet Merger - Text & Reference Protection</h3>
              </div>
              <button 
                type="button" 
                onClick={() => setShowHelpModal(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={18} />
              </button>
            </div>

            <div style={{ padding: '20px', overflowY: 'auto', fontSize: '12.5px', lineHeight: '1.6', display: 'flex', flexDirection: 'column', gap: '14px' }}>
              <div>
                <strong>1. 15–18 Digit Precision Loss Prevention:</strong>
                <p style={{ margin: '4px 0', color: 'var(--muted)' }}>
                  Standard spreadsheets convert numbers with &gt;15 digits into floating point values, truncating trailing digits into zeros or scientific notation (e.g. <code>1.23456E+15</code>).
                </p>
                <p style={{ margin: '4px 0', color: 'var(--muted)' }}>
                  The Sheet Merger reads cell text formats directly (<code>cell.w</code>) and assigns explicit string types (<code>t: 's'</code>) and text formatting (<code>z: '@'</code>) so all digits remain 100% exact.
                </p>
              </div>

              <div>
                <strong>2. Protected Reference Headers:</strong>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', marginTop: '6px' }}>
                  {textHeaders.map(h => (
                    <span key={h} style={{ background: 'var(--accent-soft)', color: 'var(--accent)', border: '1px solid var(--accent)', padding: '2px 8px', borderRadius: '4px', fontSize: '11px', fontWeight: 600 }}>
                      {h}
                    </span>
                  ))}
                </div>
              </div>

              <div>
                <strong>3. Sequence-Agnostic Column Union:</strong>
                <p style={{ margin: '4px 0', color: 'var(--muted)' }}>
                  Files with differently ordered columns or extra columns are automatically matched and aligned by column header names across all sheets.
                </p>
              </div>
            </div>

            <div style={{ padding: '12px 20px', borderTop: '1px solid var(--line)', display: 'flex', justifyContent: 'flex-end', background: 'var(--bg)' }}>
              <button 
                type="button" 
                onClick={() => setShowHelpModal(false)}
                style={{ padding: '6px 16px', background: 'var(--accent)', color: 'white', borderRadius: '6px', border: 'none', fontWeight: 600, cursor: 'pointer' }}
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}

      </div>
    </div>
  );
};

export default MergerPage;

