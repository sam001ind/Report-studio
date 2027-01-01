import { useState, useEffect, useMemo } from 'react';
import ToolTopBar from '../components/ToolTopBar';
import * as XLSX from 'xlsx';
import { 
  Link as LinkIcon, 
  QrCode, 
  Copy, 
  ExternalLink, 
  FileSpreadsheet, 
  Sparkles, 
  Check, 
  Trash2, 
  Download, 
  RefreshCw, 
  History,
  Upload,
  Globe
} from 'lucide-react';
import { readSpreadsheetFile } from '../utils/excelParser';
import { getEncryptedStorageItem, setEncryptedStorageItem } from '../utils/securityCrypto';
import { useAuth } from '../context/AuthContext';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import { confirmDialog, toast } from '../components/ui/feedback';
import {
  inAppShortUrl,
  lookUpOwnLink,
  lookUpPublicLink,
  normalizeLongUrl,
  qrDataUrl,
  randomSlug,
  saveLinks,
  shortenWithService
} from '../utils/shortLinks';

const STORAGE_KEY = 'rs_short_urls_history';

const PRIVATE_LINK_NOTE = 'This link opens only for you, while you are signed in. For a link that anyone can open, use TinyURL, or ask the administrator to add the short link function to the database.';

const QrImage = ({ text }) => {
  const [src, setSrc] = useState('');
  useEffect(() => {
    let active = true;
    qrDataUrl(text, 350).then((url) => { if (active) setSrc(url); }).catch(() => {});
    return () => { active = false; };
  }, [text]);
  return src ? <img src={src} alt="QR code of the short link" style={{ width: '110px', height: '110px', display: 'block' }} /> : <div style={{ width: '110px', height: '110px' }} />;
};

const UrlShortenerPage = () => {
  const { user, vaultReady } = useAuth() || {};
  const [activeTab, setActiveTab] = useState('single'); // 'single' | 'bulk' | 'history'

  // Single Shortener State
  const [longUrl, setLongUrl] = useState('');
  const [customSlug, setCustomSlug] = useState('');
  const [titleTag, setTitleTag] = useState('');
  const [selectedProvider, setSelectedProvider] = useState('inapp'); // 'inapp' | 'tinyurl' | 'cleanuri'
  const [isLoading, setIsLoading] = useState(false);
  const [currentResult, setCurrentResult] = useState(null);
  const [copySuccess, setCopySuccess] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');
  const [linkNote, setLinkNote] = useState('');

  // Bulk Shortener State
  const [bulkFile, setBulkFile] = useState(null);
  const [bulkColumns, setBulkColumns] = useState([]);
  const [bulkRows, setBulkRows] = useState([]);
  const [selectedUrlCol, setSelectedUrlCol] = useState('');
  const [bulkProvider, setBulkProvider] = useState('inapp');
  const [isBulkProcessing, setIsBulkProcessing] = useState(false);
  const [bulkProgress, setBulkProgress] = useState(0);
  const [bulkResults, setBulkResults] = useState(null);
  const [bulkNote, setBulkNote] = useState('');
  const [isZipping, setIsZipping] = useState(false);

  // History State
  const [historyList, setHistoryList] = useState([]);
  const [searchHistory, setSearchHistory] = useState('');

  // Load encrypted history from browser vault on mount/unlock
  useEffect(() => {
    let active = true;
    if (!vaultReady) return undefined;
    getEncryptedStorageItem(STORAGE_KEY)
      .then((saved) => {
        if (active && Array.isArray(saved)) {
          setHistoryList(saved);
        }
      })
      .catch(() => {});
    return () => { active = false; };
  }, [vaultReady]);

  // The last 50 links stay in this browser, encrypted
  const addToHistory = (entries) => {
    setHistoryList(prev => {
      const ids = new Set(entries.map((e) => e.id));
      const updated = [...entries, ...prev.filter(i => !ids.has(i.id))].slice(0, 50);
      setEncryptedStorageItem(STORAGE_KEY, updated).catch(() => {});
      return updated;
    });
  };

  const deleteHistoryItem = (id) => {
    setHistoryList(prev => {
      const updated = prev.filter(i => i.id !== id);
      setEncryptedStorageItem(STORAGE_KEY, updated).catch(() => {});
      return updated;
    });
  };

  const clearAllHistory = async () => {
    if ((await confirmDialog({ title: 'Clear history?', message: 'Are you sure you want to clear all URL shortening history?', confirmLabel: 'Clear history' }))) {
      setHistoryList([]);
      try {
        localStorage.removeItem(STORAGE_KEY);
      } catch {
        // ignore
      }
    }
  };

  const makeEntry = ({ slug, title, longUrl: target, shortUrl, provider }) => ({
    id: `url_${Date.now()}_${slug}`,
    slug,
    title,
    longUrl: target,
    shortUrl,
    provider,
    createdAt: new Date().toLocaleString('en-IN', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
    clicks: 0
  });

  // Shorten a single URL
  const handleShortenSingle = async (e) => {
    e.preventDefault();
    setErrorMsg('');
    setLinkNote('');
    setCopySuccess(false);
    setCurrentResult(null);

    const target = normalizeLongUrl(longUrl);
    if (!target) {
      setErrorMsg('This is not a web address. Example: https://example.com/page');
      return;
    }

    setIsLoading(true);
    try {
      const alias = customSlug.trim().replace(/[^a-zA-Z0-9_-]+/g, '-').replace(/^-+|-+$/g, '');
      const slug = selectedProvider === 'inapp' && alias ? alias : randomSlug();
      const title = titleTag.trim() || target.replace(/^https?:\/\//, '').slice(0, 30);
      let entry;
      if (selectedProvider === 'inapp') {
        const open = await lookUpPublicLink(slug);
        if (open.url || (alias && await lookUpOwnLink(slug))) {
          throw new Error(`The alias "${slug}" is already used. Choose another one.`);
        }
        entry = makeEntry({ slug, title, longUrl: target, shortUrl: inAppShortUrl(slug), provider: 'inapp' });
        if (!user?.id) throw new Error('Sign in first, so that the link can be saved.');
        try {
          await saveLinks([entry], user.id);
        } catch (err) {
          throw new Error(`The link could not be saved: ${err.message}`, { cause: err });
        }
        if (!open.available) setLinkNote(PRIVATE_LINK_NOTE);
      } else {
        entry = makeEntry({ slug, title, longUrl: target, shortUrl: await shortenWithService(selectedProvider, target), provider: selectedProvider });
        if (alias) setLinkNote('The alias was not used, because only the OpsGrid link can have one.');
      }
      setCurrentResult(entry);
      addToHistory([entry]);
    } catch (err) {
      setErrorMsg(err.message);
    } finally {
      setIsLoading(false);
    }
  };

  // Copy to clipboard
  const handleCopy = async (text) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopySuccess(true);
      setTimeout(() => setCopySuccess(false), 2500);
    } catch {
      toast.error('The browser did not allow copying. Select the link and copy it yourself.');
    }
  };

  const saveFile = (href, name) => {
    const a = document.createElement('a');
    a.href = href;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
  };

  const handleDownloadQR = async (shortUrl, slug) => {
    try {
      saveFile(await qrDataUrl(shortUrl), `QR_Code_${slug || 'shortlink'}.png`);
    } catch (err) {
      toast.error(`The QR code could not be made: ${err.message}`);
    }
  };

  // Handle Bulk Excel Upload
  const handleBulkUpload = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setBulkFile(file);
    setBulkResults(null);
    setBulkProgress(0);

    try {
      const { rows: json, columns: cols } = await readSpreadsheetFile(file);

      if (json.length === 0) {
        alert('Uploaded file contains no rows.');
        return;
      }

      setBulkColumns(cols);
      setBulkRows(json);

      // Auto-select column containing 'url', 'link', or 'web'
      const matchedCol = cols.find(c => /url|link|website|web|href|portal/i.test(c)) || cols[0];
      setSelectedUrlCol(matchedCol);
    } catch (err) {
      alert('Error reading Excel file: ' + err.message);
    }
  };

  // Process Bulk Shortening
  const processBulkShortening = async () => {
    if (bulkRows.length === 0 || !selectedUrlCol) {
      alert('Please upload an Excel file and select the URL column.');
      return;
    }

    setIsBulkProcessing(true);
    setBulkProgress(0);

    const total = bulkRows.length;
    const shortUrls = new Array(total).fill('');
    const notes = new Array(total).fill('');
    const entries = [];
    let done = 0;
    let isPublic = true;

    const shortenRow = async (i) => {
      const raw = String(bulkRows[i][selectedUrlCol] ?? '').trim();
      const target = normalizeLongUrl(raw);
      if (!target) {
        notes[i] = raw ? 'Not a web address' : 'Empty';
        return;
      }
      const slug = randomSlug();
      const shortUrl = bulkProvider === 'inapp' ? inAppShortUrl(slug) : await shortenWithService(bulkProvider, target);
      shortUrls[i] = shortUrl;
      entries.push(makeEntry({ slug, title: `Row ${i + 1}: ${target.replace(/^https?:\/\//, '').slice(0, 25)}`, longUrl: target, shortUrl, provider: bulkProvider }));
    };

    try {
      let next = 0;
      const worker = async () => {
        while (next < total) {
          const i = next++;
          try {
            await shortenRow(i);
          } catch (err) {
            notes[i] = err.message;
          }
          done++;
          if (bulkProvider !== 'inapp' || done === total) setBulkProgress(Math.round((done / total) * 100));
        }
      };
      await Promise.all(Array.from({ length: bulkProvider === 'inapp' ? 1 : 4 }, worker));

      if (bulkProvider === 'inapp' && entries.length > 0) {
        if (!user?.id) throw new Error('Sign in first, so that the links can be saved.');
        await saveLinks(entries, user.id);
        isPublic = (await lookUpPublicLink(entries[0].slug)).available;
      }
      addToHistory(entries.slice(-50).reverse());
      setBulkNote(isPublic ? '' : PRIVATE_LINK_NOTE.replace('This link opens', 'These links open'));
      setBulkResults(bulkRows.map((row, i) => ({
        ...row,
        Shortened_URL: shortUrls[i] || `(${notes[i]})`,
        QR_Code_File: shortUrls[i] ? qrFileName(i) : ''
      })));
    } catch (err) {
      toast.error(`The links could not be saved: ${err.message}`);
    } finally {
      setIsBulkProcessing(false);
    }
  };

  const qrFileName = (i) => `QR_row_${String(i + 1).padStart(4, '0')}.png`;

  const downloadBulkQrZip = async () => {
    setIsZipping(true);
    try {
      const { default: JSZip } = await import('jszip');
      const zip = new JSZip();
      for (const row of bulkResults) {
        if (row.QR_Code_File) zip.file(row.QR_Code_File, (await qrDataUrl(row.Shortened_URL, 500)).split(',')[1], { base64: true });
      }
      const url = URL.createObjectURL(await zip.generateAsync({ type: 'blob' }));
      saveFile(url, `QR_Codes_${(bulkFile?.name || 'Data').replace(/\.[^/.]+$/, '')}.zip`);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (err) {
      toast.error(`The QR codes could not be made: ${err.message}`);
    } finally {
      setIsZipping(false);
    }
  };

  // Download Bulk Output Excel
  const downloadBulkExcel = () => {
    if (!bulkResults || bulkResults.length === 0) return;

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(bulkResults);
    XLSX.utils.book_append_sheet(wb, ws, "Shortened_Links");
    const outName = `Shortened_URLs_${(bulkFile?.name || 'Data').replace(/\.[^/.]+$/, '')}.xlsx`;
    XLSX.writeFile(wb, outName);
  };

  // Filtered history list
  const filteredHistory = useMemo(() => {
    if (!searchHistory.trim()) return historyList;
    const q = searchHistory.toLowerCase();
    return historyList.filter(item => 
      item.title?.toLowerCase().includes(q) ||
      item.shortUrl?.toLowerCase().includes(q) ||
      item.longUrl?.toLowerCase().includes(q) ||
      item.slug?.toLowerCase().includes(q)
    );
  }, [historyList, searchHistory]);

  return (
    <div style={{ minHeight: '100vh', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="URL Shortener & QR Studio"
        subtitle="Short links, custom aliases, high-resolution QR codes, and batch shortening for Excel rosters."
        icon={LinkIcon}
        maxWidth="1280px"
      />
      <div className="og-page-wrap" style={{ maxWidth: '1280px' }}>
          <div data-tool-tabs style={{ display: 'flex', width: 'fit-content', maxWidth: '100%', marginBottom: '18px', gap: '8px', background: 'var(--surface-subtle)', padding: '4px', borderRadius: '10px', border: '1px solid var(--line)' }}>
            <button
              aria-pressed={activeTab === 'single'} onClick={() => setActiveTab('single')}
              style={{
                padding: '8px 16px',
                fontSize: '13px',
                fontWeight: 700,
                borderRadius: '8px',
                border: 'none',
                background: activeTab === 'single' ? 'var(--panel)' : 'transparent',
                color: activeTab === 'single' ? 'var(--accent)' : 'var(--muted)',
                boxShadow: activeTab === 'single' ? 'var(--shadow)' : 'none',
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px'
              }}
            >
              <Sparkles size={15} /> Single Shortener
            </button>
            <button
              aria-pressed={activeTab === 'bulk'} onClick={() => setActiveTab('bulk')}
              style={{
                padding: '8px 16px',
                fontSize: '13px',
                fontWeight: 700,
                borderRadius: '8px',
                border: 'none',
                background: activeTab === 'bulk' ? 'var(--panel)' : 'transparent',
                color: activeTab === 'bulk' ? 'var(--accent)' : 'var(--muted)',
                boxShadow: activeTab === 'bulk' ? 'var(--shadow)' : 'none',
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px'
              }}
            >
              <FileSpreadsheet size={15} /> Bulk Excel Shortener
            </button>
            <button
              aria-pressed={activeTab === 'history'} onClick={() => setActiveTab('history')}
              style={{
                padding: '8px 16px',
                fontSize: '13px',
                fontWeight: 700,
                borderRadius: '8px',
                border: 'none',
                background: activeTab === 'history' ? 'var(--panel)' : 'transparent',
                color: activeTab === 'history' ? 'var(--accent)' : 'var(--muted)',
                boxShadow: activeTab === 'history' ? 'var(--shadow)' : 'none',
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px'
              }}
            >
              <History size={15} /> History ({historyList.length})
            </button>
          </div>

      {/* TAB 1: SINGLE URL SHORTENER */}
      {activeTab === 'single' && (
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(340px, 1fr))', gap: '24px' }}>
          
          {/* Input Form Card */}
          <div className="card" style={{ padding: '28px', display: 'flex', flexDirection: 'column', gap: '20px' }}>
            <div>
              <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', fontWeight: 800 }}>Shorten a Link</h3>
              <p style={{ margin: 0, color: 'var(--muted)', fontSize: '13.5px' }}>
                Enter your destination web address and customize your link alias.
              </p>
            </div>

            <form onSubmit={handleShortenSingle} style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
              
              {/* Destination URL */}
              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                  Destination Long URL <span style={{ color: 'var(--danger)' }}>*</span>
                </label>
                <div style={{ position: 'relative' }}>
                  <Globe size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input 
                    type="text" 
                    placeholder="https://example.com/long-url-path/report-results..."
                    value={longUrl}
                    onChange={(e) => setLongUrl(e.target.value)}
                    required
                    style={{ width: '100%', paddingLeft: '38px', fontSize: '13.5px' }}
                  />
                </div>
              </div>

              {/* Custom Alias / Slug */}
              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                  Custom Alias / Slug <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 400 }}>(Optional)</span>
                </label>
                <div style={{ display: 'flex', alignItems: 'center', background: 'var(--bg)', border: '1px solid var(--line)', borderRadius: '8px', overflow: 'hidden' }}>
                  <span style={{ padding: '0 10px', fontSize: '12px', color: 'var(--muted)', fontWeight: 600, borderRight: '1px solid var(--line)' }}>
                    /s/
                  </span>
                  <input 
                    type="text" 
                    placeholder="e.g. kannur-exam-hall-2025"
                    value={customSlug}
                    onChange={(e) => setCustomSlug(e.target.value)}
                    style={{ border: 'none', background: 'transparent', flex: 1, padding: '10px 12px', fontSize: '13.5px' }}
                  />
                </div>
              </div>

              {/* Title / Description Tag */}
              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                  Title / Reference Tag <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 400 }}>(Optional)</span>
                </label>
                <input 
                  type="text" 
                  placeholder="e.g. Question Paper Packet Slip - Central Hall"
                  value={titleTag}
                  onChange={(e) => setTitleTag(e.target.value)}
                  style={{ width: '100%', fontSize: '13.5px' }}
                />
              </div>

              {/* Provider Selection */}
              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                  Shortening Engine:
                </label>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '8px' }}>
                  {[
                    { id: 'inapp', label: 'OpsGrid Workbench Domain', desc: 'Direct /s/ alias' },
                    { id: 'tinyurl', label: 'TinyURL', desc: 'tinyurl.com' },
                    { id: 'cleanuri', label: 'CleanURI', desc: 'cleanuri.com' }
                  ].map(p => (
                    <button
                      key={p.id}
                      type="button"
                      onClick={() => setSelectedProvider(p.id)}
                      style={{
                        padding: '10px 8px',
                        borderRadius: '8px',
                        border: selectedProvider === p.id ? '1.5px solid var(--accent)' : '1px solid var(--line)',
                        background: selectedProvider === p.id ? 'rgba(23,107,135,0.08)' : 'var(--panel)',
                        color: selectedProvider === p.id ? 'var(--accent)' : 'var(--ink)',
                        cursor: 'pointer',
                        textAlign: 'center'
                      }}
                    >
                      <div style={{ fontSize: '12px', fontWeight: 700 }}>{p.label}</div>
                      <div style={{ fontSize: '10px', color: 'var(--muted)', marginTop: '2px' }}>{p.desc}</div>
                    </button>
                  ))}
                </div>
              </div>

              {errorMsg && (
                <div style={{ padding: '10px 14px', background: 'rgba(239, 68, 68, 0.1)', color: 'var(--danger)', borderRadius: '8px', fontSize: '13px' }}>
                  {errorMsg}
                </div>
              )}

              <button 
                type="submit" 
                disabled={isLoading}
                style={{ marginTop: '8px', padding: '12px', fontSize: '14.5px', fontWeight: 800, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: '8px' }}
              >
                {isLoading ? <RefreshCw size={16} className="spin" /> : <Sparkles size={16} />}
                {isLoading ? 'Generating Short Link...' : 'Generate Short Link & QR Code'}
              </button>

            </form>
          </div>

          {/* Generated Result & QR Code Card */}
          <div className="card" style={{ padding: '28px', display: 'flex', flexDirection: 'column', justifyContent: 'space-between', border: currentResult ? '1.5px solid var(--accent)' : '1px solid var(--line)' }}>
            {currentResult ? (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                  <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 800, color: 'var(--accent)' }}>
                    ✨ Link Ready!
                  </h3>
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '3px 8px', borderRadius: '10px', background: 'rgba(16,185,129,0.15)', color: '#059669' }}>
                    ACTIVE
                  </span>
                </div>

                {/* Shortened URL Box */}
                <div style={{ background: 'var(--bg)', padding: '16px', borderRadius: '10px', border: '1px solid var(--line)' }}>
                  <div style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase', marginBottom: '6px' }}>
                    Shortened URL
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '12px' }}>
                    <input 
                      type="text" 
                      readOnly 
                      value={currentResult.shortUrl} 
                      style={{ flex: 1, fontWeight: 700, color: 'var(--accent)', fontSize: '14px', background: 'var(--panel)' }}
                    />
                    <button 
                      onClick={() => handleCopy(currentResult.shortUrl)}
                      style={{ padding: '9px 14px', fontSize: '13px', display: 'inline-flex', alignItems: 'center', gap: '6px' }}
                    >
                      {copySuccess ? <Check size={15} /> : <Copy size={15} />}
                      {copySuccess ? 'Copied!' : 'Copy'}
                    </button>
                    <a 
                      href={currentResult.longUrl} 
                      target="_blank" 
                      rel="noopener noreferrer"
                      className="button secondary"
                      style={{ padding: '9px 12px', display: 'inline-flex', alignItems: 'center' }}
                      title="Open destination link"
                    >
                      <ExternalLink size={15} />
                    </a>
                  </div>

                  <div style={{ fontSize: '12px', color: 'var(--muted)', wordBreak: 'break-all' }}>
                    <strong>Destination:</strong> {currentResult.longUrl}
                  </div>
                </div>

                {linkNote && <div className="ui-banner ui-banner--warning"><div className="ui-banner__body">{linkNote}</div></div>}

                {/* QR Code Section */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '20px', background: 'var(--bg)', padding: '16px', borderRadius: '10px', border: '1px solid var(--line)' }}>
                  <div style={{ background: 'white', padding: '8px', borderRadius: '8px', border: '1px solid var(--line)', flexShrink: 0 }}>
                    <QrImage text={currentResult.shortUrl} />
                  </div>

                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
                    <div style={{ fontSize: '14px', fontWeight: 700 }}>Scan QR Code</div>
                    <div style={{ fontSize: '12px', color: 'var(--muted)' }}>
                      High-resolution scannable code pointing to your short link.
                    </div>
                    <button 
                      className="secondary"
                      onClick={() => handleDownloadQR(currentResult.shortUrl, currentResult.slug)}
                      style={{ alignSelf: 'flex-start', display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '6px 12px' }}
                    >
                      <Download size={14} /> Download QR PNG
                    </button>
                  </div>
                </div>

              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', height: '100%', textAlign: 'center', padding: '40px 20px', color: 'var(--muted)' }}>
                <QrCode size={56} style={{ opacity: 0.25, marginBottom: '14px' }} />
                <div style={{ fontSize: '16px', fontWeight: 700, color: 'var(--ink)', marginBottom: '4px' }}>
                  No Link Generated Yet
                </div>
                <p style={{ fontSize: '13px', maxWidth: '300px', margin: 0 }}>
                  Enter any web address on the left and click Generate to create your instant shortened URL and QR code.
                </p>
              </div>
            )}
          </div>

        </div>
      )}

      {/* TAB 2: BULK EXCEL SHORTENER */}
      {activeTab === 'bulk' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          
          <div className="card" style={{ padding: '28px' }}>
            <div style={{ marginBottom: '20px' }}>
              <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', fontWeight: 800 }}>Batch Shorten URLs from Excel / CSV</h3>
              <p style={{ margin: 0, color: 'var(--muted)', fontSize: '13.5px' }}>
                Upload any spreadsheet with long web links. The studio will process all rows, create shortened URLs and QR codes, and export an updated Excel workbook.
              </p>
            </div>

            {/* Upload Area */}
            <div style={{ border: '2px dashed var(--line)', borderRadius: '12px', padding: '28px', textAlign: 'center', background: 'var(--bg)', marginBottom: '20px' }}>
              <Upload size={32} color="var(--accent)" style={{ margin: '0 auto 10px', opacity: 0.8 }} />
              <div style={{ fontWeight: 700, fontSize: '14.5px', marginBottom: '6px' }}>
                {bulkFile ? bulkFile.name : 'Upload Spreadsheet (.xlsx, .xls, .csv)'}
              </div>
              <p style={{ color: 'var(--muted)', fontSize: '12.5px', margin: '0 0 16px 0' }}>
                Supports university exam rosters, candidate sheets, hall tickets, certificate listings
              </p>
              <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap' }}>
                <label className="button" style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', cursor: 'pointer', padding: '9px 20px', fontSize: '13.5px' }}>
                  Browse Excel File
                  <input type="file" accept=".xlsx, .xls, .csv" onChange={handleBulkUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.urlShortenerBulk)}
                  title="Download guided Bulk URL Shortener template with 3 sample rows and Instructions_Guide"
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '9px 16px', fontSize: '13px', fontWeight: 600, background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '6px', cursor: 'pointer' }}
                >
                  <FileSpreadsheet size={14} color="var(--accent)" /> Template (.xlsx)
                </button>
              </div>
            </div>

            {bulkColumns.length > 0 && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '16px', background: 'var(--bg)', padding: '20px', borderRadius: '10px', border: '1px solid var(--line)', marginBottom: '20px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                    Select Long URL Column:
                  </label>
                  <select 
                    value={selectedUrlCol} 
                    onChange={(e) => setSelectedUrlCol(e.target.value)}
                    style={{ width: '100%', padding: '9px 12px', fontSize: '13.5px' }}
                  >
                    {bulkColumns.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                    Shortening Engine:
                  </label>
                  <select 
                    value={bulkProvider} 
                    onChange={(e) => setBulkProvider(e.target.value)}
                    style={{ width: '100%', padding: '9px 12px', fontSize: '13.5px' }}
                  >
                    <option value="inapp">OpsGrid Workbench Domain (/s/)</option>
                    <option value="tinyurl">TinyURL</option>
                  </select>
                </div>
              </div>
            )}

            {isBulkProcessing && (
              <div style={{ marginBottom: '20px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                  <span>Processing Links...</span>
                  <span>{bulkProgress}%</span>
                </div>
                <div style={{ height: '8px', background: 'var(--line)', borderRadius: '4px', overflow: 'hidden' }}>
                  <div style={{ width: `${bulkProgress}%`, height: '100%', background: 'var(--accent)', transition: 'width 0.2s ease' }} />
                </div>
              </div>
            )}

            {bulkRows.length > 0 && !bulkResults && (
              <button 
                onClick={processBulkShortening}
                disabled={isBulkProcessing}
                style={{ padding: '12px 24px', fontSize: '14.5px', fontWeight: 800, display: 'inline-flex', alignItems: 'center', gap: '8px' }}
              >
                {isBulkProcessing ? 'Processing Records...' : `Batch Shorten ${bulkRows.length} Rows →`}
              </button>
            )}

            {bulkResults && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', background: 'rgba(16,185,129,0.1)', padding: '16px 20px', borderRadius: '10px', border: '1px solid rgba(16,185,129,0.3)' }}>
                  <div>
                    <strong style={{ color: '#059669', fontSize: '15px' }}>Made {bulkResults.filter((r) => r.QR_Code_File).length} short links from {bulkResults.length} rows</strong>
                    <div style={{ fontSize: '12.5px', color: 'var(--muted)', marginTop: '2px' }}>
                      The Excel file has two new columns, <strong>Shortened_URL</strong> and <strong>QR_Code_File</strong>. The ZIP has the QR pictures with those names.
                    </div>
                  </div>
                  <button 
                    onClick={downloadBulkExcel}
                    style={{ padding: '10px 20px', fontSize: '14px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '8px' }}
                  >
                    <Download size={16} /> Download Enriched Excel (.xlsx)
                  </button>
                  <button
                    type="button"
                    className="secondary"
                    onClick={downloadBulkQrZip}
                    disabled={isZipping || !bulkResults.some((r) => r.QR_Code_File)}
                    style={{ padding: '10px 20px', fontSize: '14px', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '8px' }}
                  >
                    <QrCode size={16} /> {isZipping ? 'Making QR codes...' : 'Download QR codes (ZIP)'}
                  </button>
                </div>
                {bulkNote && <div className="ui-banner ui-banner--warning"><div className="ui-banner__body">{bulkNote}</div></div>}

                {/* Preview Table */}
                <div style={{ overflowX: 'auto', maxHeight: '300px', border: '1px solid var(--line)', borderRadius: '8px' }}>
                  <table style={{ width: '100%', fontSize: '12px', borderCollapse: 'collapse' }}>
                    <thead>
                      <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)' }}>
                        <th style={{ padding: '8px 10px', textAlign: 'left' }}>#</th>
                        <th style={{ padding: '8px 10px', textAlign: 'left' }}>Original URL</th>
                        <th style={{ padding: '8px 10px', textAlign: 'left' }}>Shortened URL</th>
                        <th style={{ padding: '8px 10px', textAlign: 'left' }}>QR Code File</th>
                      </tr>
                    </thead>
                    <tbody>
                      {bulkResults.slice(0, 5).map((r, idx) => (
                        <tr key={idx} style={{ borderBottom: '1px solid var(--line)' }}>
                          <td style={{ padding: '8px 10px', color: 'var(--muted)' }}>{idx + 1}</td>
                          <td style={{ padding: '8px 10px', maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{r[selectedUrlCol]}</td>
                          <td style={{ padding: '8px 10px', color: 'var(--accent)', fontWeight: 600 }}>{r.Shortened_URL}</td>
                          <td style={{ padding: '8px 10px', color: 'var(--muted)' }}>{r.QR_Code_File}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

          </div>

        </div>
      )}

      {/* TAB 3: LINK HISTORY & ANALYTICS */}
      {activeTab === 'history' && (
        <div className="card" style={{ padding: '28px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '14px', marginBottom: '20px' }}>
            <div>
              <h3 style={{ margin: '0 0 4px 0', fontSize: '18px', fontWeight: 800 }}>Short Link History</h3>
              <p style={{ margin: 0, color: 'var(--muted)', fontSize: '13px' }}>
                All generated short links stored locally and synced.
              </p>
            </div>

            <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
              <input 
                type="text" 
                placeholder="Search history..."
                value={searchHistory}
                onChange={(e) => setSearchHistory(e.target.value)}
                style={{ padding: '7px 12px', fontSize: '13px', width: '220px' }}
              />
              {historyList.length > 0 && (
                <button className="secondary" onClick={clearAllHistory} style={{ padding: '7px 12px', fontSize: '12.5px', color: 'var(--danger)' }}>
                  Clear History
                </button>
              )}
            </div>
          </div>

          {filteredHistory.length > 0 ? (
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                <thead>
                  <tr style={{ background: 'var(--bg)', borderBottom: '2px solid var(--line)' }}>
                    <th style={{ padding: '10px 12px', textAlign: 'left' }}>Tag / Title</th>
                    <th style={{ padding: '10px 12px', textAlign: 'left' }}>Short Link</th>
                    <th style={{ padding: '10px 12px', textAlign: 'left' }}>Destination URL</th>
                    <th style={{ padding: '10px 12px', textAlign: 'center' }}>Created</th>
                    <th style={{ padding: '10px 12px', textAlign: 'center' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredHistory.map((item) => (
                    <tr key={item.id} style={{ borderBottom: '1px solid var(--line)' }}>
                      <td style={{ padding: '10px 12px', fontWeight: 600 }}>{item.title}</td>
                      <td style={{ padding: '10px 12px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                          <span style={{ color: 'var(--accent)', fontWeight: 700 }}>{item.shortUrl}</span>
                          <button 
                            onClick={() => handleCopy(item.shortUrl)}
                            style={{ background: 'none', border: 'none', padding: '2px', cursor: 'pointer', color: 'var(--muted)' }}
                            title="Copy link"
                          >
                            <Copy size={14} />
                          </button>
                        </div>
                      </td>
                      <td style={{ padding: '10px 12px', color: 'var(--muted)', maxWidth: '280px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {item.longUrl}
                      </td>
                      <td style={{ padding: '10px 12px', textAlign: 'center', fontSize: '11.5px', color: 'var(--muted)' }}>
                        {item.createdAt}
                      </td>
                      <td style={{ padding: '10px 12px', textAlign: 'center' }}>
                        <div style={{ display: 'flex', justifyContent: 'center', gap: '8px' }}>
                          <button 
                            className="secondary"
                            onClick={() => handleDownloadQR(item.shortUrl, item.slug)}
                            style={{ padding: '4px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                            title="Download QR code"
                          >
                            <QrCode size={13} /> QR
                          </button>
                          <a 
                            href={item.longUrl} 
                            target="_blank" 
                            rel="noopener noreferrer"
                            className="button secondary"
                            style={{ padding: '4px 8px', fontSize: '11px', display: 'inline-flex', alignItems: 'center' }}
                            title="Visit destination link"
                          >
                            <ExternalLink size={13} />
                          </a>
                          <button 
                            onClick={() => deleteHistoryItem(item.id)}
                            style={{ background: 'none', border: 'none', padding: '4px', cursor: 'pointer', color: 'var(--danger)' }}
                            title="Delete"
                          >
                            <Trash2 size={14} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div style={{ textAlign: 'center', padding: '40px', color: 'var(--muted)' }}>
              No shortened links found in history.
            </div>
          )}
        </div>
      )}

      </div>
    </div>
  );
};

export default UrlShortenerPage;
