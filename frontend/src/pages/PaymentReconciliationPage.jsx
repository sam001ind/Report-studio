import { useState, useMemo, useDeferredValue } from 'react';
import { Link } from 'react-router-dom';
import HeaderControls from '../components/HeaderControls';
import * as XLSX from 'xlsx';
import {
  isSuccessStatus,
  isFailedStatus,
  extractDateRange,
  getVal,
  parsePaymentWorkbook,
  extractSheetRowsWithHeaderScan,
  detectGatewayFromRows,
  pickDefaultSheetName,
  extractGatewayRecord,
  reconcilePayments,
  forceTextColumns,
  buildAtomTicketWorkbook,
  buildEpayTicketWorkbook
} from '../utils/paymentReconciliationHelpers';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  CreditCard,
  Upload,
  ArrowRightLeft,
  CheckCircle2,
  AlertTriangle,
  XCircle,
  Clock,
  Search,
  Download,
  Copy,
  Check,
  RotateCcw,
  FileSpreadsheet,
  Layers,
  Sparkles,
  ArrowLeft,
  ShieldAlert,
  ShieldCheck,
  Calendar,
  Trash2,
  Plus
} from 'lucide-react';

// Demo datasets for one-click testing (Fully fictional/hypothetical sample data)
const DEMO_UPS_DATA = [
  {
    TRANSACTIONDATE: '2099-04-17 12:18:27',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 645,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417000000010',
    TRANSCATIONREFERENCENUMBER: '9000000000015',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000001',
    REF2: 3360,
    REF3: 71,
    REF4: 159258,
    REF5: 78,
    CLIENTSYNCDATE: '2099-04-17 14:30:00',
    UPSSTATUS: 'reconciled'
  },
  {
    TRANSACTIONDATE: '2099-04-17 14:53:23',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 965,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417000000008',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000002',
    REF2: 21876,
    REF3: 45,
    REF4: 159410,
    REF5: 112,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'initiated'
  },
  {
    TRANSACTIONDATE: '2099-04-17 21:00:10',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 785,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417000000009',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000003',
    REF2: 3514,
    REF3: 82,
    REF4: 159820,
    REF5: 94,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'initiated'
  },
  {
    TRANSACTIONDATE: '2099-04-18 12:36:26',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 1440,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990418000000011',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000004',
    REF2: 30462,
    REF3: 118,
    REF4: 160112,
    REF5: 412,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'Failed'
  },
  {
    TRANSACTIONDATE: '2099-04-22 11:12:16',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 1365,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990422000000012',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000005',
    REF2: 30950,
    REF3: 130,
    REF4: 161278,
    REF5: 498,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'Failed'
  },
  {
    TRANSACTIONDATE: '2099-04-24 20:43:24',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 213,
    PURPOSENAME: 'Revaluation_New',
    AMOUNT: 1325,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990424000000013',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Application for Revaluation',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000006',
    REF2: 18844,
    REF3: 92,
    REF4: 162004,
    REF5: 120,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'Failed'
  },
  {
    TRANSACTIONDATE: '2099-04-25 09:15:40',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 212,
    PURPOSENAME: 'Recounting',
    AMOUNT: 280,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990425000000014',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Application for Recounting',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000007',
    REF2: 19230,
    REF3: 14,
    REF4: 162540,
    REF5: 35,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'Failed'
  },
  {
    TRANSACTIONDATE: '2099-04-26 16:20:10',
    CLIENTAPPLICATIONID: 114,
    NAME: 'Alpha University',
    TRANSACTIONPURPOSEID: 267,
    PURPOSENAME: 'Student Exam form Submission',
    AMOUNT: 850,
    CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990426000000015',
    TRANSCATIONREFERENCENUMBER: 'NA',
    DESCRIPTION: 'Online Exam Form Submission',
    OTHERPARAMETERS: 'goLang',
    REF1: '2099010000000008',
    REF2: 7412,
    REF3: 50,
    REF4: 163012,
    REF5: 80,
    CLIENTSYNCDATE: null,
    UPSSTATUS: 'initiated'
  }
];

const DEMO_GATEWAY_DATA = [
  // SBI ePay rows (Fictionalized)
  {
    'TRANSACTION REQUEST DATE & TIME': '2099-04-17 21:00:10',
    'TRANSACTION SUCCESS DATE & TIME': '2099-04-17 21:01:11',
    ATRN: '5000000000010',
    'MERCHANT ORDER NO': '20990417000000009',
    'GATEWAY TRACE NUMBER': '100000000016',
    'MERCHANT ORDER AMOUNT': 785,
    STATUS: 'SUCCESS',
    'STATUS DESCRIPTION': 'Transaction Paid Out',
    'GATEWAY NAME': 'State Bank of India',
    'PAY MODE CODE': 'UPI',
    'CIN NUMBER': '10000000000000000029'
  },
  {
    'TRANSACTION REQUEST DATE & TIME': '2099-04-17 14:53:23',
    'TRANSACTION SUCCESS DATE & TIME': '2099-04-17 14:54:10',
    ATRN: '6000000000013',
    'MERCHANT ORDER NO': '20990417000000008',
    'GATEWAY TRACE NUMBER': '600000000019',
    'MERCHANT ORDER AMOUNT': 965,
    STATUS: 'SUCCESS',
    'STATUS DESCRIPTION': 'Transaction Paid Out',
    'GATEWAY NAME': 'State Bank of India',
    'PAY MODE CODE': 'UPI',
    'CIN NUMBER': '10000000000000000030'
  },
  {
    'TRANSACTION REQUEST DATE & TIME': '2099-04-18 12:36:26',
    'TRANSACTION SUCCESS DATE & TIME': '2099-04-18 12:38:02',
    ATRN: '7000000000014',
    'MERCHANT ORDER NO': '20990418000000011',
    'GATEWAY TRACE NUMBER': '100000000020',
    'MERCHANT ORDER AMOUNT': 1440,
    STATUS: 'SUCCESS',
    'STATUS DESCRIPTION': 'Transaction Paid Out',
    'GATEWAY NAME': 'State Bank of India',
    'PAY MODE CODE': 'NetBanking',
    'CIN NUMBER': '10000000000000000031'
  },
  // ATOM rows (Fictionalized)
  {
    'Merchant Name': 'SAMPLE UNIVERSITY',
    'Merchant ID': '600001',
    'Atom Txn ID': '10000000000003',
    'Merchant Txn ID': '20990422000000012',
    Amount: '1365.00',
    'Txn Date': '22-Apr-2099 11:15:30',
    'Txn Status': 'OK',
    'Recon Status': 'RS',
    'Bank Ref No': '600000000021',
    'Auth No.': '100000000024',
    Description: 'TRANSACTION IS SUCCESSFUL',
    Udf2: 'student.alpha@example.com',
    Udf3: '9999900001'
  },
  {
    'Merchant Name': 'SAMPLE UNIVERSITY',
    'Merchant ID': '600001',
    'Atom Txn ID': '10000000000004',
    'Merchant Txn ID': '20990424000000013',
    Amount: '1325.00',
    'Txn Date': '24-Apr-2099 20:47:09',
    'Txn Status': 'OK',
    'Recon Status': 'RS',
    'Bank Ref No': '600000000022',
    'Auth No.': '100000000025',
    Description: 'TRANSACTION IS SUCCESSFUL',
    Udf2: 'student.beta@example.com',
    Udf3: '9999900002'
  },
  {
    'Merchant Name': 'SAMPLE UNIVERSITY',
    'Merchant ID': '600001',
    'Atom Txn ID': '10000000000005',
    'Merchant Txn ID': '20990425000000014',
    Amount: '280.00',
    'Txn Date': '25-Apr-2099 09:18:22',
    'Txn Status': 'FAILED',
    'Recon Status': 'RNS',
    'Bank Ref No': '600000000023',
    'Auth No.': '',
    Description: 'TRANSACTION FAILED / USER CANCELLED',
    Udf2: 'student.gamma@example.com',
    Udf3: '9999900003'
  }
];

// Helper normalizers & Excel formatting utilities
const formatFileSize = (bytes) => {
  if (!bytes && bytes !== 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
};

export default function PaymentReconciliationPage() {
  // Multi-File Upload States
  const [upsFiles, setUpsFiles] = useState([]);
  const [gatewayFiles, setGatewayFiles] = useState([]);

  // Flattened active rows across files
  const upsRawRows = useMemo(() => {
    return upsFiles.flatMap((f) =>
      (f.rows || []).map((r) => ({
        ...r,
        _sourceFileName: f.name,
        _sourceFileId: f.id
      }))
    );
  }, [upsFiles]);

  const gatewayRawRows = useMemo(() => {
    return gatewayFiles.flatMap((f) =>
      (f.rows || []).map((r) => ({
        ...r,
        _sourceFileName: f.name,
        _sourceFileId: f.id,
        _fileGateway: f.detectedGateway
      }))
    );
  }, [gatewayFiles]);

  // Gateway mode: 'auto' | 'atom' | 'epay'
  const [gatewayType, setGatewayType] = useState('auto');

  // Summary detected gateway label
  const detectedGateway = useMemo(() => {
    if (!gatewayFiles || gatewayFiles.length === 0) return null;
    const atomCount = gatewayFiles.filter((f) => f.detectedGateway === 'ATOM').length;
    const epayCount = gatewayFiles.filter((f) => f.detectedGateway === 'SBI_EPAY').length;
    if (atomCount > 0 && epayCount > 0) {
      return `SBI ePay (${epayCount}) & ATOM (${atomCount})`;
    }
    if (epayCount > 0) return 'SBI_EPAY';
    if (atomCount > 0) return 'ATOM';
    return 'Generic Gateway';
  }, [gatewayFiles]);

  // Status & Filtering
  const [statusFilter, setStatusFilter] = useState('ACTION_NEEDED'); // 'ALL' | 'ACTION_NEEDED' | 'RECONCILED' | 'BOTH_FAILED' | 'DISCREPANCY' | 'MISSING_IN_GATEWAY'
  const [purposeFilter, setPurposeFilter] = useState('ALL');
  const [gatewaySourceFilter, setGatewaySourceFilter] = useState('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const deferredSearchQuery = useDeferredValue(searchQuery);
  const [, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState('Ready for upload. Drop your UPS Report and Gateway (ATOM / SBI ePay) files.');
  const [statusType, setStatusType] = useState('info'); // 'info' | 'success' | 'warning' | 'error'

  // Pagination & Density
  const [pageSize, setPageSize] = useState(50);
  const [page, setPage] = useState(0);
  const [tableDensity, setTableDensity] = useState('normal'); // 'compact' | 'normal' | 'comfortable'

  // Clipboard copy state
  const [copiedType, setCopiedType] = useState(null);

  // Handle UPS file upload (supports multiple files with smart header scanning)
  const handleUpsUpload = async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setIsProcessing(true);
    setStatusMsg(`Parsing ${files.length} University Payment System (UPS) report(s)...`);
    setStatusType('info');

    try {
      const parsedList = await Promise.all(
        files.map(async (file) => {
          const buffer = await file.arrayBuffer();
          const wb = parsePaymentWorkbook(buffer);
          const defaultSheet = pickDefaultSheetName(wb, ['ups', 'failed', 'transaction', 'payment']);
          const rows = extractSheetRowsWithHeaderScan(wb.Sheets[defaultSheet], 'ups');
          return {
            id: `${file.name}_${file.size}_${Date.now()}_${Math.random().toString(36).substring(2, 6)}`,
            name: file.name,
            size: file.size,
            sizeFormatted: formatFileSize(file.size),
            workbook: wb,
            sheetNames: wb.SheetNames,
            selectedSheet: defaultSheet,
            rows
          };
        })
      );

      setUpsFiles((prev) => {
        const existingKeys = new Set(prev.map((f) => `${f.name}_${f.size}`));
        const filteredNew = parsedList.filter((f) => !existingKeys.has(`${f.name}_${f.size}`));
        return [...prev, ...filteredNew];
      });

      const totalLoaded = parsedList.reduce((acc, f) => acc + f.rows.length, 0);
      setStatusMsg(`Loaded ${totalLoaded} records from ${parsedList.length} UPS file(s)!`);
      setStatusType('success');
    } catch (err) {
      console.error('UPS Parse Error:', err);
      setStatusMsg(`Failed to parse UPS report(s): ${err.message}`);
      setStatusType('error');
    } finally {
      setIsProcessing(false);
      if (e.target) e.target.value = '';
    }
  };

  const handleUpsFileSheetChange = (fileId, newSheet) => {
    setUpsFiles((prev) =>
      prev.map((f) => {
        if (f.id !== fileId) return f;
        const rows = extractSheetRowsWithHeaderScan(f.workbook.Sheets[newSheet], 'ups');
        return {
          ...f,
          selectedSheet: newSheet,
          rows
        };
      })
    );
  };

  const handleRemoveUpsFile = (fileId) => {
    setUpsFiles((prev) => prev.filter((f) => f.id !== fileId));
  };

  const handleClearUpsFiles = () => {
    setUpsFiles([]);
    setStatusMsg('Cleared all UPS reports.');
    setStatusType('info');
  };

  // Handle Gateway file upload (supports multiple files across different gateways)
  const handleGatewayUpload = async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setIsProcessing(true);
    setStatusMsg(`Parsing ${files.length} Payment Gateway report(s)...`);
    setStatusType('info');

    try {
      const parsedList = await Promise.all(
        files.map(async (file) => {
          const buffer = await file.arrayBuffer();
          const wb = parsePaymentWorkbook(buffer);
          const defaultSheet = pickDefaultSheetName(wb, ['epay', 'atom', 'settlement', 'success', 'mis']);
          const rows = extractSheetRowsWithHeaderScan(wb.Sheets[defaultSheet], 'gateway');
          const detected = detectGatewayFromRows(rows);
          return {
            id: `${file.name}_${file.size}_${Date.now()}_${Math.random().toString(36).substring(2, 6)}`,
            name: file.name,
            size: file.size,
            sizeFormatted: formatFileSize(file.size),
            workbook: wb,
            sheetNames: wb.SheetNames,
            selectedSheet: defaultSheet,
            rows,
            detectedGateway: detected
          };
        })
      );

      setGatewayFiles((prev) => {
        const existingKeys = new Set(prev.map((f) => `${f.name}_${f.size}`));
        const filteredNew = parsedList.filter((f) => !existingKeys.has(`${f.name}_${f.size}`));
        return [...prev, ...filteredNew];
      });

      const totalLoaded = parsedList.reduce((acc, f) => acc + f.rows.length, 0);
      const providers = Array.from(
        new Set(
          parsedList.map((f) =>
            f.detectedGateway === 'SBI_EPAY' ? 'SBI ePay' : f.detectedGateway === 'ATOM' ? 'ATOM' : 'Gateway'
          )
        )
      ).join(' + ');

      setStatusMsg(`Loaded ${totalLoaded} records from ${parsedList.length} Gateway report(s) [${providers}]!`);
      setStatusType('success');
    } catch (err) {
      console.error('Gateway Parse Error:', err);
      setStatusMsg(`Failed to parse Gateway report(s): ${err.message}`);
      setStatusType('error');
    } finally {
      setIsProcessing(false);
      if (e.target) e.target.value = '';
    }
  };

  const handleGatewayFileSheetChange = (fileId, newSheet) => {
    setGatewayFiles((prev) =>
      prev.map((f) => {
        if (f.id !== fileId) return f;
        const rows = extractSheetRowsWithHeaderScan(f.workbook.Sheets[newSheet], 'gateway');
        const detected = detectGatewayFromRows(rows);
        return {
          ...f,
          selectedSheet: newSheet,
          rows,
          detectedGateway: detected
        };
      })
    );
  };

  const handleRemoveGatewayFile = (fileId) => {
    setGatewayFiles((prev) => prev.filter((f) => f.id !== fileId));
  };

  const handleClearGatewayFiles = () => {
    setGatewayFiles([]);
    setStatusMsg('Cleared all Gateway reports.');
    setStatusType('info');
  };

  // Load Demo Data
  const handleLoadDemoData = () => {
    const demoUps = [
      {
        id: 'demo_ups_1',
        name: 'DEMO_UPS_Exam_Reval_Report.xlsx',
        size: 15420,
        sizeFormatted: '15.1 KB',
        sheetNames: ['Sheet1'],
        selectedSheet: 'Sheet1',
        rows: DEMO_UPS_DATA
      }
    ];

    const demoGateways = [
      {
        id: 'demo_atom_1',
        name: 'DEMO_ATOM_Settlement_April.xlsx',
        size: 12400,
        sizeFormatted: '12.1 KB',
        sheetNames: ['ATOM_Settlement'],
        selectedSheet: 'ATOM_Settlement',
        rows: DEMO_GATEWAY_DATA.filter((r) => r['Merchant Txn ID'] || r['Atom Txn ID']),
        detectedGateway: 'ATOM'
      },
      {
        id: 'demo_epay_2',
        name: 'DEMO_SBI_ePay_MIS_April.xlsx',
        size: 18200,
        sizeFormatted: '17.8 KB',
        sheetNames: ['ePay_MIS'],
        selectedSheet: 'ePay_MIS',
        rows: DEMO_GATEWAY_DATA.filter((r) => r['MERCHANT ORDER NO'] || r['ATRN']),
        detectedGateway: 'SBI_EPAY'
      }
    ];

    setUpsFiles(demoUps);
    setGatewayFiles(demoGateways);
    setStatusMsg('Loaded official demonstration datasets with simulated multi-gateway ATOM and SBI ePay files!');
    setStatusType('success');
  };

  const handleResetAll = () => {
    setUpsFiles([]);
    setGatewayFiles([]);
    setStatusMsg('Ready for upload. Drop your UPS Report and Gateway (ATOM / SBI ePay) files.');
    setStatusType('info');
    setPage(0);
    setSearchQuery('');
  };

  // Extracted Date Ranges for Individual Uploaded Reports
  const upsDateRange = useMemo(() => {
    if (!upsRawRows || upsRawRows.length === 0) {
      return extractDateRange([]);
    }
    const dates = upsRawRows.map((r) =>
      getVal(r, 'TRANSACTIONDATE', 'TransactionDate', 'Date', 'Created At', 'TRANSACTION_DATE', 'Txn Date', 'TxnDate', 'CLIENTSYNCDATE')
    );
    return extractDateRange(dates);
  }, [upsRawRows]);

  const gatewayDateRange = useMemo(() => {
    if (!gatewayRawRows || gatewayRawRows.length === 0) {
      return extractDateRange([]);
    }
    const dates = gatewayRawRows.map((r) => extractGatewayRecord(r, gatewayType).txnDate);
    return extractDateRange(dates);
  }, [gatewayRawRows, gatewayType]);

  // Reconciliation Pipeline (via verified O(N+M) engine)
  const { reconciledRecords, kpiSummary, uniquePurposes } = useMemo(
    () =>
      reconcilePayments(upsRawRows, gatewayRawRows, {
        gatewayType,
        upsDateRange,
        gatewayDateRange
      }),
    [upsRawRows, gatewayRawRows, gatewayType, upsDateRange, gatewayDateRange]
  );

  // Filtered display records
  const filteredRecords = useMemo(() => {
    return reconciledRecords.filter((r) => {
      // Category / Status Tab Filter
      if (statusFilter !== 'ALL' && r.category !== statusFilter) {
        return false;
      }

      // Purpose Filter
      if (purposeFilter !== 'ALL' && r.purpose !== purposeFilter) {
        return false;
      }

      // Gateway Source Filter
      if (gatewaySourceFilter !== 'ALL') {
        if (gatewaySourceFilter === 'ATOM' && !r.gatewayName.includes('ATOM')) return false;
        if (gatewaySourceFilter === 'SBI_EPAY' && !r.gatewayName.includes('SBI')) return false;
      }

      // Search Query
      if (deferredSearchQuery.trim()) {
        const q = deferredSearchQuery.toLowerCase().trim();
        const refMatch = r.refNo.toLowerCase().includes(q);
        const prnMatch = r.prn.toLowerCase().includes(q);
        const nameMatch = r.studentName.toLowerCase().includes(q);
        const bankMatch = r.gatewayBankRef.toLowerCase().includes(q) || r.gatewayTxnId.toLowerCase().includes(q);
        const descMatch = r.remarks.toLowerCase().includes(q);
        if (!refMatch && !prnMatch && !nameMatch && !bankMatch && !descMatch) return false;
      }

      return true;
    });
  }, [reconciledRecords, statusFilter, purposeFilter, gatewaySourceFilter, deferredSearchQuery]);

  // Paginated Rows
  const paginatedRows = useMemo(() => {
    if (pageSize === 'ALL') return filteredRecords;
    const start = page * Number(pageSize);
    return filteredRecords.slice(start, start + Number(pageSize));
  }, [filteredRecords, page, pageSize]);

  const totalPages = pageSize === 'ALL' ? 1 : Math.ceil(filteredRecords.length / Number(pageSize));

  // Copy Actionable PRNs
  const handleCopyActionablePrns = () => {
    const actionable = reconciledRecords.filter((r) => r.category === 'ACTION_NEEDED' && r.prn && r.prn !== 'UNKNOWN (Gateway Only)');
    const prnList = Array.from(new Set(actionable.map((r) => r.prn))).join('\n');
    if (!prnList) {
      alert('No Actionable PRNs to copy.');
      return;
    }
    navigator.clipboard.writeText(prnList);
    setCopiedType('prn');
    setTimeout(() => setCopiedType(null), 2500);
  };

  // Copy Actionable Reference Numbers (SQL IN clause format)
  const handleCopyActionableRefs = () => {
    const actionable = reconciledRecords.filter((r) => r.category === 'ACTION_NEEDED');
    const refs = Array.from(new Set(actionable.map((r) => `'${r.refNo}'`))).join(', ');
    if (!refs) {
      alert('No Actionable Reference Numbers to copy.');
      return;
    }
    navigator.clipboard.writeText(refs);
    setCopiedType('ref');
    setTimeout(() => setCopiedType(null), 2500);
  };

  // 1. Export UPS Fix / Sync File (.xlsx)
  const handleDownloadUpsSyncFile = () => {
    const actionable = reconciledRecords.filter((r) => r.category === 'ACTION_NEEDED');
    if (!actionable.length) {
      alert('No Actionable (UPS Failed / Gateway Paid) records to export.');
      return;
    }

    const exportRows = actionable.map((r) => {
      const u = r.rawUps || {};
      return {
        TRANSACTIONDATE: u.TRANSACTIONDATE || r.upsDate,
        CLIENTAPPLICATIONID: u.CLIENTAPPLICATIONID || 114,
        NAME: u.NAME || r.studentName,
        TRANSACTIONPURPOSEID: u.TRANSACTIONPURPOSEID || '',
        PURPOSENAME: u.PURPOSENAME || r.purpose,
        AMOUNT: r.amount || r.gatewayAmount,
        CLIENTAPPTRANSCATIONREFERENCENUMBER: r.refNo,
        TRANSCATIONREFERENCENUMBER: r.gatewayTxnId !== '—' ? r.gatewayTxnId : r.gatewayBankRef,
        DESCRIPTION: u.DESCRIPTION || 'Online Fee Payment',
        OTHERPARAMETERS: u.OTHERPARAMETERS || 'goLang',
        REF1_PRN: r.prn,
        REF2: u.REF2 || '',
        REF3: u.REF3 || '',
        REF4: u.REF4 || '',
        REF5: u.REF5 || '',
        CLIENTSYNCDATE: new Date().toISOString().replace('T', ' ').substring(0, 19),
        CURRENT_UPS_STATUS: r.upsStatus,
        RECOMMENDED_STATUS: 'Success',
        GATEWAY_NAME: r.gatewayName,
        GATEWAY_STATUS: r.gatewayStatus,
        GATEWAY_BANK_REF: r.gatewayBankRef,
        RECONCILIATION_NOTE: 'Paid in Gateway. Update status in UPS to complete candidate registration.'
      };
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(exportRows);
    ws['!cols'] = Object.keys(exportRows[0] || {}).map((k) => ({ wch: Math.max(k.length + 4, 15) }));
    forceTextColumns(ws, [
      'CLIENTAPPTRANSCATIONREFERENCENUMBER',
      'TRANSCATIONREFERENCENUMBER',
      'REF1_PRN',
      'GATEWAY_BANK_REF'
    ]);
    XLSX.utils.book_append_sheet(wb, ws, 'UPS_Sync_Update_List');

    const fileName = `UPS_Failed_Gateway_Success_Sync_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
    setStatusMsg(`Downloaded UPS Update Sheet (${fileName}) with ${exportRows.length} records!`);
    setStatusType('success');
  };

  // 2. Export Full Comprehensive Reconciliation Report
  const handleDownloadFullReport = () => {
    if (!reconciledRecords.length) {
      alert('No reconciliation data available to export.');
      return;
    }

    const wb = XLSX.utils.book_new();

    // Sheet 1: Summary KPIs
    const summaryRows = [
      ['KANNUR UNIVERSITY - FEE PAYMENT RECONCILIATION AUDIT REPORT', ''],
      ['Generated On', new Date().toLocaleString()],
      ['UPS Source File(s)', upsFiles.length > 0 ? upsFiles.map((f) => `${f.name} (${f.rows.length} rows)`).join('; ') : 'Manual / Demo Data'],
      ['Gateway Source File(s)', gatewayFiles.length > 0 ? gatewayFiles.map((f) => `${f.name} [${f.detectedGateway === 'SBI_EPAY' ? 'SBI ePay' : f.detectedGateway === 'ATOM' ? 'ATOM' : 'Gateway'}] (${f.rows.length} rows)`).join('; ') : 'Manual / Demo Data'],
      ['Transaction Start Date (Earliest)', kpiSummary.dateSummary?.startDateTimeStr || kpiSummary.dateSummary?.startDateStr || 'N/A'],
      ['Transaction End Date (Latest)', kpiSummary.dateSummary?.endDateTimeStr || kpiSummary.dateSummary?.endDateStr || 'N/A'],
      ['Transaction Period Duration', kpiSummary.dateSummary?.daysSpan !== undefined ? `${kpiSummary.dateSummary.daysSpan} Day(s)` : 'N/A'],
      ['UPS Dataset Period', kpiSummary.dateSummary?.upsStartDateStr !== '—' ? `${kpiSummary.dateSummary.upsStartDateStr} to ${kpiSummary.dateSummary.upsEndDateStr}` : 'N/A'],
      ['Gateway Dataset Period', kpiSummary.dateSummary?.gatewayStartDateStr !== '—' ? `${kpiSummary.dateSummary.gatewayStartDateStr} to ${kpiSummary.dateSummary.gatewayEndDateStr}` : 'N/A'],
      ['', ''],
      ['Metric', 'Count / Value'],
      ['Total Transactions Analyzed', kpiSummary.total],
      ['CRITICAL: UPS Failed / Initiated but Gateway SUCCESS (Action Needed)', kpiSummary.actionNeededCount],
      ['Total Recoverable Fee Amount (₹)', kpiSummary.actionNeededAmount],
      ['Fully Reconciled Transactions (Both Success)', kpiSummary.reconciledCount],
      ['Total Reconciled Amount (₹)', kpiSummary.reconciledAmount],
      ['Both Failed / Incomplete', kpiSummary.bothFailedCount],
      ['Discrepancies / Amount Mismatches', kpiSummary.discrepancyCount],
      ['Missing in Gateway (Dropped Attempts)', kpiSummary.missingInGatewayCount],
      ['Missing in UPS (Gateway Only)', kpiSummary.missingInUpsCount],
      ['Missing in UPS — Gateway PAID (Count)', kpiSummary.missingInUpsPaidCount || 0],
      ['Missing in UPS — Gateway PAID Amount (₹)', kpiSummary.missingInUpsPaidAmount || 0]
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    wsSummary['!cols'] = [{ wch: 55 }, { wch: 35 }];
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Executive_Summary');

    // Helper for table sheet
    const makeSheet = (records) => {
      const data = records.map((r) => ({
        'Transaction Ref No': r.refNo,
        'Student PRN (REF1)': r.prn,
        'Student / Billing Name': r.studentName,
        'Purpose': r.purpose,
        'UPS Amount (₹)': r.amount,
        'Gateway Amount (₹)': r.gatewayAmount,
        'UPS Status': r.upsStatus,
        'UPS Txn Date': r.upsDate,
        'Gateway Provider': r.gatewayName,
        'Gateway Status': r.gatewayStatus,
        'Recon Status (RS/RNS)': r.reconStatus || '—',
        'Settlement Date': r.settlementDate || '—',
        'Gateway Txn ID': r.gatewayTxnId,
        'Bank Ref / Trace No': r.gatewayBankRef,
        'Gateway Date': r.gatewayDate,
        'Reconciliation Category': r.category,
        'Source UPS File': r.sourceUpsFile || '—',
        'Source Gateway File': r.sourceGatewayFile || '—',
        'Audit Remarks': r.remarks
      }));
      const ws = XLSX.utils.json_to_sheet(data);
      if (data.length) {
        ws['!cols'] = Object.keys(data[0]).map((k) => ({ wch: Math.max(k.length + 3, 16) }));
        forceTextColumns(ws, ['Transaction Ref No', 'Student PRN (REF1)', 'Gateway Txn ID', 'Bank Ref / Trace No']);
      }
      return ws;
    };

    // Sheet 2: Action Needed
    const actionList = reconciledRecords.filter((r) => r.category === 'ACTION_NEEDED');
    if (actionList.length) XLSX.utils.book_append_sheet(wb, makeSheet(actionList), 'Action_Needed_Paid');

    // Sheet 3: Missing in UPS (Gateway Unrecorded)
    const missingUpsList = reconciledRecords.filter((r) => r.category === 'MISSING_IN_UPS');
    if (missingUpsList.length) XLSX.utils.book_append_sheet(wb, makeSheet(missingUpsList), 'Missing_In_UPS');

    // Sheet 4: Discrepancies
    const discList = reconciledRecords.filter((r) => r.category === 'DISCREPANCY');
    if (discList.length) XLSX.utils.book_append_sheet(wb, makeSheet(discList), 'Discrepancies');

    // Sheet 5: Fully Reconciled
    const reconciledList = reconciledRecords.filter((r) => r.category === 'RECONCILED');
    if (reconciledList.length) XLSX.utils.book_append_sheet(wb, makeSheet(reconciledList), 'Fully_Reconciled');

    // Sheet 6: Missing in Gateway
    const missingList = reconciledRecords.filter((r) => r.category === 'MISSING_IN_GATEWAY');
    if (missingList.length) XLSX.utils.book_append_sheet(wb, makeSheet(missingList), 'Missing_In_Gateway');

    // Sheet 7: All Records
    XLSX.utils.book_append_sheet(wb, makeSheet(reconciledRecords), 'All_Records');

    const fileName = `Fee_Payment_Reconciliation_Full_Report_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
    setStatusMsg(`Downloaded Full Audit Report (${fileName}) with all tabs!`);
    setStatusType('success');
  };

  // 3. Export ATOM Reconciliation Ticket Format (.xlsx)
  const handleDownloadAtomTicketFormat = () => {
    if (!reconciledRecords.length) {
      alert('No reconciliation data available to generate ATOM ticket Excel.');
      return;
    }
    const { wb, rowCount, rnsCount, filename } = buildAtomTicketWorkbook(reconciledRecords);
    XLSX.writeFile(wb, filename);
    setStatusMsg(
      rowCount > 0
        ? `Downloaded Atom Reconciliation Ticket Format (${filename}) with ${rowCount} row(s) (${rnsCount} Recon RNS)!`
        : `Downloaded Atom Reconciliation Ticket Format template (${filename}).`
    );
    setStatusType('success');
  };

  // 4. Export SBI ePay Reconciliation Ticket Format (.xlsx)
  const handleDownloadEpayTicketFormat = () => {
    if (!reconciledRecords.length) {
      alert('No reconciliation data available to generate ePay ticket Excel.');
      return;
    }
    const { wb, rowCount, filename } = buildEpayTicketWorkbook(reconciledRecords);
    XLSX.writeFile(wb, filename);
    setStatusMsg(
      rowCount > 0
        ? `Downloaded ePay Reconciliation Ticket Format (${filename}) with ${rowCount} SBI ePay row(s) across 2 sheets (UPS failed & ePay transaction)!`
        : `Downloaded ePay Reconciliation Ticket Format (${filename}) template with 2 sheets (UPS failed & ePay transaction).`
    );
    setStatusType('success');
  };

  return (
    <div style={styles.container}>
      {/* Top Header */}
      <header className="og-glass-nav" style={{ ...styles.header, background: 'var(--glass-nav)' }}>
        <div style={styles.headerLeft}>
          <Link to="/" className="og-back-btn">
            <ArrowLeft size={14} />
            <span>Portal</span>
          </Link>
          <div style={styles.divider} />
          <div style={styles.titleBadge}>
            <CreditCard size={20} color="var(--accent)" />
            <h1 style={styles.title}>Fee Payment Reconciliation Engine</h1>
            <span style={styles.badge}>UPS vs ATOM & SBI ePay</span>
          </div>
        </div>
        <div style={styles.headerRight}>
          <button
            type="button"
            style={styles.demoBtn}
            onClick={handleLoadDemoData}
            title="Load sample test datasets from real university scenarios"
          >
            <Sparkles size={14} />
            <span>Load Sample Data</span>
          </button>
          <button
            type="button"
            style={styles.resetBtn}
            onClick={handleResetAll}
            title="Reset and clear uploaded data"
          >
            <RotateCcw size={14} />
            <span>Reset</span>
          </button>
          <HeaderControls />
        </div>
      </header>

      {/* Main Content Area */}
      <div style={styles.content}>
        {/* Upload Zone (Dual Dropboxes - Multi-File Supported) */}
        <div style={styles.uploadGrid}>
          {/* Box 1: UPS Reports */}
          <div style={styles.uploadCard}>
            <div style={styles.cardHeader}>
              <div style={styles.cardHeaderTitle}>
                <div style={{ ...styles.iconBox, background: 'rgba(23, 107, 135, 0.12)', color: 'var(--accent)' }}>
                  <FileSpreadsheet size={18} />
                </div>
                <div>
                  <h3 style={styles.cardTitle}>1. University Payment System (UPS) Reports</h3>
                  <p style={styles.cardSub}>Upload 1 or more UPS Transaction Exports (.xlsx, .xls, .csv)</p>
                </div>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: '4px' }}>
                <button
                  type="button"
                  onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.paymentUps)}
                  title="Download guided UPS template with 3 sample rows and Instructions_Guide"
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px',
                    padding: '4px 8px',
                    fontSize: '11px',
                    fontWeight: 600,
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    border: '1px solid var(--line)',
                    borderRadius: '5px',
                    cursor: 'pointer'
                  }}
                >
                  <FileSpreadsheet size={12} color="var(--accent)" /> UPS Template (.xlsx)
                </button>
                {upsFiles.length > 0 && (
                  <span style={styles.filePill}>
                    <CheckCircle2 size={12} color="#10b981" />
                    {upsFiles.length} File{upsFiles.length > 1 ? 's' : ''} • {upsRawRows.length} Rows
                  </span>
                )}
                {upsDateRange.hasDates && (
                  <span
                    style={styles.datePill}
                    title={`UPS Earliest: ${upsDateRange.startDateTimeStr} | Latest: ${upsDateRange.endDateTimeStr}`}
                  >
                    <Calendar size={11} color="var(--accent)" />
                    {upsDateRange.startDateStr} – {upsDateRange.endDateStr}
                    {upsDateRange.daysSpan > 0 && (
                      <span style={styles.dateSpanPill}>
                        ({upsDateRange.daysSpan} {upsDateRange.daysSpan === 1 ? 'day' : 'days'})
                      </span>
                    )}
                  </span>
                )}
              </div>
            </div>

            <div style={styles.dropZone}>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                multiple
                onChange={handleUpsUpload}
                style={styles.fileInput}
                id="ups-file-input"
              />
              <label htmlFor="ups-file-input" style={styles.dropLabel}>
                <Upload size={24} color="var(--accent)" />
                <span style={{ fontWeight: 600, fontSize: '13px', marginTop: '6px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                  {upsFiles.length > 0 && <Plus size={14} />}
                  {upsFiles.length === 0
                    ? 'Choose or Drag & Drop UPS Reports (Multi-File Supported)'
                    : `Add More UPS Files (${upsFiles.length} currently uploaded)`}
                </span>
                <span style={{ fontSize: '11px', color: 'var(--muted)' }}>
                  Select multiple files simultaneously or add more anytime
                </span>
              </label>
            </div>

            {/* Uploaded UPS Files List */}
            {upsFiles.length > 0 && (
              <div style={styles.filesListContainer}>
                <div style={styles.filesListHeader}>
                  <span style={styles.filesListTitle}>Uploaded UPS Files ({upsFiles.length})</span>
                  <button
                    type="button"
                    style={styles.clearAllBtn}
                    onClick={handleClearUpsFiles}
                    title="Clear all uploaded UPS files"
                  >
                    Clear All
                  </button>
                </div>
                <div style={styles.filesScrollList}>
                  {upsFiles.map((f) => (
                    <div key={f.id} style={styles.fileChip}>
                      <div style={styles.fileChipLeft}>
                        <FileSpreadsheet size={15} color="var(--accent)" />
                        <div style={{ display: 'flex', flexDirection: 'column', minWidth: 0 }}>
                          <span style={styles.fileChipName} title={f.name}>
                            {f.name}
                          </span>
                          <span style={styles.fileChipMeta}>
                            {f.sizeFormatted} • {f.rows.length} rows
                          </span>
                        </div>
                      </div>
                      <div style={styles.fileChipRight}>
                        {f.sheetNames.length > 1 && (
                          <select
                            value={f.selectedSheet}
                            onChange={(e) => handleUpsFileSheetChange(f.id, e.target.value)}
                            style={styles.sheetMiniSelect}
                            title="Select worksheet for this file"
                          >
                            {f.sheetNames.map((s) => (
                              <option key={s} value={s}>
                                {s}
                              </option>
                            ))}
                          </select>
                        )}
                        <button
                          type="button"
                          style={styles.fileRemoveBtn}
                          onClick={() => handleRemoveUpsFile(f.id)}
                          title={`Remove ${f.name}`}
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>

          {/* Box 2: Payment Gateway Reports */}
          <div style={styles.uploadCard}>
            <div style={styles.cardHeader}>
              <div style={styles.cardHeaderTitle}>
                <div style={{ ...styles.iconBox, background: 'rgba(99, 102, 241, 0.12)', color: '#6366f1' }}>
                  <ArrowRightLeft size={18} />
                </div>
                <div>
                  <h3 style={styles.cardTitle}>2. Payment Gateway Reports (ATOM & SBI ePay)</h3>
                  <p style={styles.cardSub}>Upload multiple settlement / MIS reports across different gateways</p>
                </div>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: '4px' }}>
                <button
                  type="button"
                  onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.paymentGateway)}
                  title="Download guided ATOM & SBI ePay template (both sheets with 3 sample rows + Instructions_Guide)"
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px',
                    padding: '4px 8px',
                    fontSize: '11px',
                    fontWeight: 600,
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    border: '1px solid var(--line)',
                    borderRadius: '5px',
                    cursor: 'pointer'
                  }}
                >
                  <FileSpreadsheet size={12} color="#6366f1" /> Gateway Template (.xlsx)
                </button>
                {gatewayFiles.length > 0 && (
                  <span style={{ ...styles.filePill, background: 'rgba(99, 102, 241, 0.12)', color: '#6366f1' }}>
                    <CheckCircle2 size={12} color="#6366f1" />
                    {gatewayFiles.length} File{gatewayFiles.length > 1 ? 's' : ''} • {gatewayRawRows.length} Rows [{detectedGateway || 'Detected'}]
                  </span>
                )}
                {gatewayDateRange.hasDates && (
                  <span
                    style={{ ...styles.datePill, borderColor: 'rgba(99, 102, 241, 0.3)', color: '#4f46e5' }}
                    title={`Gateway Earliest: ${gatewayDateRange.startDateTimeStr} | Latest: ${gatewayDateRange.endDateTimeStr}`}
                  >
                    <Calendar size={11} color="#6366f1" />
                    {gatewayDateRange.startDateStr} – {gatewayDateRange.endDateStr}
                    {gatewayDateRange.daysSpan > 0 && (
                      <span style={{ ...styles.dateSpanPill, background: 'rgba(99, 102, 241, 0.15)', color: '#4338ca' }}>
                        ({gatewayDateRange.daysSpan} {gatewayDateRange.daysSpan === 1 ? 'day' : 'days'})
                      </span>
                    )}
                  </span>
                )}
              </div>
            </div>

            <div style={styles.dropZone}>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                multiple
                onChange={handleGatewayUpload}
                style={styles.fileInput}
                id="gateway-file-input"
              />
              <label htmlFor="gateway-file-input" style={styles.dropLabel}>
                <Upload size={24} color="#6366f1" />
                <span style={{ fontWeight: 600, fontSize: '13px', marginTop: '6px', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                  {gatewayFiles.length > 0 && <Plus size={14} />}
                  {gatewayFiles.length === 0
                    ? 'Choose or Drag & Drop Gateway Reports (ATOM & SBI ePay)'
                    : `Add More Gateway Files (${gatewayFiles.length} currently uploaded)`}
                </span>
                <span style={{ fontSize: '11px', color: 'var(--muted)' }}>
                  Upload ATOM & SBI ePay files together — auto-detects each provider automatically
                </span>
              </label>
            </div>

            <div style={styles.gatewayControlsRow}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Provider Mode:</span>
                <div style={styles.segmentedControl}>
                  <button
                    type="button"
                    style={{ ...styles.segmentBtn, ...(gatewayType === 'auto' ? styles.segmentBtnActive : {}) }}
                    onClick={() => setGatewayType('auto')}
                  >
                    Auto-Detect (Mixed)
                  </button>
                  <button
                    type="button"
                    style={{ ...styles.segmentBtn, ...(gatewayType === 'atom' ? styles.segmentBtnActive : {}) }}
                    onClick={() => setGatewayType('atom')}
                  >
                    ATOM Only
                  </button>
                  <button
                    type="button"
                    style={{ ...styles.segmentBtn, ...(gatewayType === 'epay' ? styles.segmentBtnActive : {}) }}
                    onClick={() => setGatewayType('epay')}
                  >
                    SBI ePay Only
                  </button>
                </div>
              </div>
            </div>

            {/* Uploaded Gateway Files List */}
            {gatewayFiles.length > 0 && (
              <div style={styles.filesListContainer}>
                <div style={styles.filesListHeader}>
                  <span style={styles.filesListTitle}>Uploaded Gateway Files ({gatewayFiles.length})</span>
                  <button
                    type="button"
                    style={styles.clearAllBtn}
                    onClick={handleClearGatewayFiles}
                    title="Clear all uploaded Gateway files"
                  >
                    Clear All
                  </button>
                </div>
                <div style={styles.filesScrollList}>
                  {gatewayFiles.map((f) => (
                    <div key={f.id} style={styles.fileChip}>
                      <div style={styles.fileChipLeft}>
                        <ArrowRightLeft
                          size={15}
                          color={f.detectedGateway === 'ATOM' ? '#8b5cf6' : '#3b82f6'}
                        />
                        <div style={{ display: 'flex', flexDirection: 'column', minWidth: 0 }}>
                          <span style={styles.fileChipName} title={f.name}>
                            {f.name}
                          </span>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            <span style={styles.fileChipMeta}>
                              {f.sizeFormatted} • {f.rows.length} rows
                            </span>
                            <span
                              style={{
                                ...styles.gatewayTag,
                                background:
                                  f.detectedGateway === 'ATOM'
                                    ? 'rgba(139, 92, 246, 0.12)'
                                    : 'rgba(59, 130, 246, 0.12)',
                                color: f.detectedGateway === 'ATOM' ? '#7c3aed' : '#2563eb'
                              }}
                            >
                              {f.detectedGateway === 'SBI_EPAY'
                                ? 'SBI ePay'
                                : f.detectedGateway === 'ATOM'
                                ? 'ATOM'
                                : 'Gateway'}
                            </span>
                          </div>
                        </div>
                      </div>
                      <div style={styles.fileChipRight}>
                        {f.sheetNames.length > 1 && (
                          <select
                            value={f.selectedSheet}
                            onChange={(e) => handleGatewayFileSheetChange(f.id, e.target.value)}
                            style={styles.sheetMiniSelect}
                            title="Select worksheet for this file"
                          >
                            {f.sheetNames.map((s) => (
                              <option key={s} value={s}>
                                {s}
                              </option>
                            ))}
                          </select>
                        )}
                        <button
                          type="button"
                          style={styles.fileRemoveBtn}
                          onClick={() => handleRemoveGatewayFile(f.id)}
                          title={`Remove ${f.name}`}
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Live Feedback Status Banner */}
        <div style={{ ...styles.statusBanner, ...styles[`status_${statusType}`] }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            {statusType === 'success' && <CheckCircle2 size={16} color="#10b981" />}
            {statusType === 'warning' && <AlertTriangle size={16} color="#f59e0b" />}
            {statusType === 'error' && <XCircle size={16} color="#ef4444" />}
            {statusType === 'info' && <Clock size={16} color="var(--accent)" />}
            <span style={{ fontSize: '12.5px', fontWeight: 500 }}>{statusMsg}</span>
          </div>
          {reconciledRecords.length > 0 && (
            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
              <button
                type="button"
                style={styles.quickExportBtn}
                onClick={handleDownloadUpsSyncFile}
                disabled={kpiSummary.actionNeededCount === 0}
                title="Download Excel sheet with only transactions that paid at gateway but failed in UPS"
              >
                <Download size={13} />
                <span>Export UPS Sync List ({kpiSummary.actionNeededCount})</span>
              </button>
              <button
                type="button"
                style={{ ...styles.quickExportBtn, background: 'var(--panel)', border: '1px solid #7c3aed', color: 'var(--purple-ink)' }}
                onClick={handleDownloadAtomTicketFormat}
                title="Download Excel formatted for raising ATOM / NTT DATA Reconciliation Tickets (includes Recon Status RNS & RS details)"
              >
                <FileSpreadsheet size={13} />
                <span>Atom Ticket Format ({kpiSummary.atomTicketCount || 0})</span>
              </button>
              <button
                type="button"
                style={{ ...styles.quickExportBtn, background: 'var(--panel)', border: '1px solid #2563eb', color: 'var(--info-ink)' }}
                onClick={handleDownloadEpayTicketFormat}
                title="Download Excel formatted for raising SBI ePay Reconciliation Tickets (Merchant Order No, ATRN, CIN, Gateway Trace)"
              >
                <FileSpreadsheet size={13} />
                <span>ePay Ticket Format ({kpiSummary.epayTicketCount || 0})</span>
              </button>
              <button
                type="button"
                style={{ ...styles.quickExportBtn, background: 'var(--accent)', color: '#fff' }}
                onClick={handleDownloadFullReport}
                title="Download complete multi-tab reconciliation report"
              >
                <FileSpreadsheet size={13} />
                <span>Full Audit Report</span>
              </button>
            </div>
          )}
        </div>

        {/* KPI Dashboard Cards & Transaction Window */}
        {reconciledRecords.length > 0 && (
          <>
            {/* Transaction Date Window Overview Banner */}
            {kpiSummary.dateSummary?.hasDates && (
              <div style={styles.dateOverviewCard}>
                <div style={styles.dateOverviewLeft}>
                  <div style={styles.dateIconCircle}>
                    <Calendar size={22} color="var(--accent)" />
                  </div>
                  <div>
                    <div style={styles.dateOverviewHeaderRow}>
                      <span style={styles.dateOverviewTitle}>Report Transaction Window</span>
                      {kpiSummary.dateSummary.daysSpan >= 0 && (
                        <span style={styles.dateOverviewBadge}>
                          {kpiSummary.dateSummary.daysSpan === 0
                            ? 'Single Day Duration'
                            : `${kpiSummary.dateSummary.daysSpan} Day${kpiSummary.dateSummary.daysSpan > 1 ? 's' : ''} Span`}
                        </span>
                      )}
                      {kpiSummary.dateSummary.hasDiscrepancy && (
                        <span
                          style={styles.dateDiscrepancyBadge}
                          title="The date ranges between UPS and Gateway files do not match exactly. Verify report filters."
                        >
                          <AlertTriangle size={12} />
                          Date Span Discrepancy
                        </span>
                      )}
                    </div>
                    <div style={styles.dateOverviewDatesRow}>
                      <div style={styles.dateEndpoint}>
                        <span style={styles.dateEndpointLabel}>START DATE & TIME</span>
                        <span style={styles.dateEndpointValue}>
                          {kpiSummary.dateSummary.startDateTimeStr || kpiSummary.dateSummary.startDateStr}
                        </span>
                      </div>
                      <div style={styles.dateArrowDivider}>➔</div>
                      <div style={styles.dateEndpoint}>
                        <span style={styles.dateEndpointLabel}>END DATE & TIME</span>
                        <span style={styles.dateEndpointValue}>
                          {kpiSummary.dateSummary.endDateTimeStr || kpiSummary.dateSummary.endDateStr}
                        </span>
                      </div>
                    </div>
                  </div>
                </div>

                <div style={styles.dateOverviewRight}>
                  <div style={styles.dateSourceBlock}>
                    <span style={styles.dateSourceLabel}>UPS File Window</span>
                    <span style={styles.dateSourceValue}>
                      {kpiSummary.dateSummary.upsStartDateStr !== '—'
                        ? `${kpiSummary.dateSummary.upsStartDateStr} to ${kpiSummary.dateSummary.upsEndDateStr}`
                        : 'No timestamps'}
                    </span>
                  </div>
                  <div style={styles.dateSourceDivider} />
                  <div style={styles.dateSourceBlock}>
                    <span style={styles.dateSourceLabel}>Gateway File Window</span>
                    <span style={styles.dateSourceValue}>
                      {kpiSummary.dateSummary.gatewayStartDateStr !== '—'
                        ? `${kpiSummary.dateSummary.gatewayStartDateStr} to ${kpiSummary.dateSummary.gatewayEndDateStr}`
                        : 'No timestamps'}
                    </span>
                  </div>
                </div>
              </div>
            )}

            <div style={styles.kpiGrid}>
            {/* 1. Action Needed (Critical Alert) */}
            <div
              style={{
                ...styles.kpiCard,
                border: '1.5px solid #ef4444',
                background: statusFilter === 'ACTION_NEEDED' ? 'rgba(239, 68, 68, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('ACTION_NEEDED');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={{ ...styles.kpiTitle, color: '#ef4444', fontWeight: 700 }}>
                  ⚠️ ACTION NEEDED (UPS Failed / Gateway Paid)
                </span>
                <ShieldAlert size={18} color="#ef4444" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 800, color: '#ef4444' }}>
                  {kpiSummary.actionNeededCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Recoverable Fee: <strong style={{ color: 'var(--ink)' }}>₹{kpiSummary.actionNeededAmount.toLocaleString()}</strong>
                </div>
              </div>
              <div style={styles.kpiFooterNote}>
                Students charged by gateway; fee status missing in UPS!
              </div>
            </div>

            {/* 2. Reconciled Success */}
            <div
              style={{
                ...styles.kpiCard,
                border: '1px solid var(--line)',
                background: statusFilter === 'RECONCILED' ? 'rgba(16, 185, 129, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('RECONCILED');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={{ ...styles.kpiTitle, color: '#10b981' }}>✅ Fully Reconciled</span>
                <ShieldCheck size={18} color="#10b981" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 800, color: '#10b981' }}>
                  {kpiSummary.reconciledCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Total Collected: <strong style={{ color: 'var(--ink)' }}>₹{kpiSummary.reconciledAmount.toLocaleString()}</strong>
                </div>
              </div>
              <div style={styles.kpiFooterNote}>Recorded & verified in both UPS and Gateway</div>
            </div>

            {/* 3. Both Failed */}
            <div
              style={{
                ...styles.kpiCard,
                border: '1px solid var(--line)',
                background: statusFilter === 'BOTH_FAILED' ? 'rgba(148, 163, 184, 0.12)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('BOTH_FAILED');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={styles.kpiTitle}>Clean Failures</span>
                <XCircle size={18} color="var(--muted)" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 700, color: 'var(--ink)' }}>
                  {kpiSummary.bothFailedCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Incomplete attempts (No funds debited)
                </div>
              </div>
              <div style={styles.kpiFooterNote}>Both systems report failed / cancelled</div>
            </div>

            {/* 4. Missing in UPS (Gateway Recorded, Absent in UPS) */}
            <div
              style={{
                ...styles.kpiCard,
                border: kpiSummary.missingInUpsPaidCount > 0 ? '1.5px solid #f97316' : '1px solid var(--line)',
                background: statusFilter === 'MISSING_IN_UPS' ? 'rgba(249, 115, 22, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('MISSING_IN_UPS');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={{ ...styles.kpiTitle, color: '#ea580c', fontWeight: 700 }}>Missing in UPS</span>
                <AlertTriangle size={18} color="#ea580c" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 700, color: '#ea580c' }}>
                  {kpiSummary.missingInUpsCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Gateway Paid: <strong style={{ color: 'var(--ink)' }}>{kpiSummary.missingInUpsPaidCount || 0} (₹{(kpiSummary.missingInUpsPaidAmount || 0).toLocaleString()})</strong>
                </div>
              </div>
              <div style={styles.kpiFooterNote}>Present in Gateway but absent in UPS export</div>
            </div>

            {/* 5. Discrepancies (Status / Amount Mismatch / Reversal) */}
            <div
              style={{
                ...styles.kpiCard,
                border: kpiSummary.discrepancyCount > 0 ? '1.5px solid #dc2626' : '1px solid var(--line)',
                background: statusFilter === 'DISCREPANCY' ? 'rgba(220, 38, 38, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('DISCREPANCY');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={{ ...styles.kpiTitle, color: '#dc2626', fontWeight: 700 }}>Discrepancies</span>
                <ShieldAlert size={18} color="#dc2626" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 700, color: '#dc2626' }}>
                  {kpiSummary.discrepancyCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Mismatch / Reversal: <strong style={{ color: 'var(--ink)' }}>₹{(kpiSummary.discrepancyAmount || 0).toLocaleString()}</strong>
                </div>
              </div>
              <div style={styles.kpiFooterNote}>UPS Success vs GW Fail, or Amount mismatch</div>
            </div>

            {/* 6. Missing in Gateway */}
            <div
              style={{
                ...styles.kpiCard,
                border: '1px solid var(--line)',
                background: statusFilter === 'MISSING_IN_GATEWAY' ? 'rgba(245, 158, 11, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('MISSING_IN_GATEWAY');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={{ ...styles.kpiTitle, color: '#f59e0b' }}>Missing in Gateway</span>
                <AlertTriangle size={18} color="#f59e0b" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 700, color: '#f59e0b' }}>
                  {kpiSummary.missingInGatewayCount}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  {kpiSummary.missingInGatewayPaidCount > 0
                    ? `⚠️ ${kpiSummary.missingInGatewayPaidCount} marked Paid in UPS`
                    : 'Abandoned before payment gateway'}
                </div>
              </div>
              <div style={styles.kpiFooterNote}>Initiated in UPS but absent in Gateway</div>
            </div>

            {/* 7. Total Transactions */}
            <div
              style={{
                ...styles.kpiCard,
                border: '1px solid var(--line)',
                background: statusFilter === 'ALL' ? 'rgba(23, 107, 135, 0.08)' : 'var(--panel)',
                cursor: 'pointer'
              }}
              onClick={() => {
                setStatusFilter('ALL');
                setPage(0);
              }}
            >
              <div style={styles.kpiHeader}>
                <span style={styles.kpiTitle}>Total Analyzed</span>
                <Layers size={18} color="var(--accent)" />
              </div>
              <div style={styles.kpiBody}>
                <div style={{ fontSize: '24px', fontWeight: 700, color: 'var(--ink)' }}>
                  {kpiSummary.total}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Combined unique payment events
                </div>
                {kpiSummary.dateSummary?.hasDates && (
                  <div style={styles.kpiDatePill}>
                    <Calendar size={11} color="var(--accent)" />
                    <span>{kpiSummary.dateSummary.startDateStr} – {kpiSummary.dateSummary.endDateStr}</span>
                  </div>
                )}
              </div>
              <div style={styles.kpiFooterNote}>Click to view all transactions</div>
            </div>
          </div>
        </>
      )}

        {/* Toolbar: Category Tabs, Search, Purpose Filter, Action Buttons */}
        {reconciledRecords.length > 0 && (
          <div style={styles.toolbarCard}>
            <div style={styles.tabsRow}>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'ACTION_NEEDED' ? styles.tabBtnAlert : {})
                }}
                onClick={() => {
                  setStatusFilter('ACTION_NEEDED');
                  setPage(0);
                }}
              >
                ⚠️ Action Needed ({kpiSummary.actionNeededCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'RECONCILED' ? styles.tabBtnActive : {})
                }}
                onClick={() => {
                  setStatusFilter('RECONCILED');
                  setPage(0);
                }}
              >
                ✅ Reconciled ({kpiSummary.reconciledCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'BOTH_FAILED' ? styles.tabBtnActive : {})
                }}
                onClick={() => {
                  setStatusFilter('BOTH_FAILED');
                  setPage(0);
                }}
              >
                Both Failed ({kpiSummary.bothFailedCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'MISSING_IN_UPS' ? styles.tabBtnActive : {})
                }}
                onClick={() => {
                  setStatusFilter('MISSING_IN_UPS');
                  setPage(0);
                }}
              >
                Missing in UPS ({kpiSummary.missingInUpsCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'DISCREPANCY' ? styles.tabBtnAlert : {})
                }}
                onClick={() => {
                  setStatusFilter('DISCREPANCY');
                  setPage(0);
                }}
              >
                Discrepancies ({kpiSummary.discrepancyCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'MISSING_IN_GATEWAY' ? styles.tabBtnActive : {})
                }}
                onClick={() => {
                  setStatusFilter('MISSING_IN_GATEWAY');
                  setPage(0);
                }}
              >
                Missing in Gateway ({kpiSummary.missingInGatewayCount})
              </button>
              <button
                type="button"
                style={{
                  ...styles.tabBtn,
                  ...(statusFilter === 'ALL' ? styles.tabBtnActive : {})
                }}
                onClick={() => {
                  setStatusFilter('ALL');
                  setPage(0);
                }}
              >
                All Records ({kpiSummary.total})
              </button>
            </div>

            <div style={styles.filterControlsRow}>
              {/* Search */}
              <div style={styles.searchBox}>
                <Search size={14} color="var(--muted)" />
                <input
                  type="text"
                  placeholder="Search PRN, Txn Ref, Student Name, Bank Ref..."
                  value={searchQuery}
                  onChange={(e) => {
                    setSearchQuery(e.target.value);
                    setPage(0);
                  }}
                  style={styles.searchInput}
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--muted)' }}
                  >
                    ✕
                  </button>
                )}
              </div>

              {/* Purpose Filter */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Purpose:</span>
                <select
                  value={purposeFilter}
                  onChange={(e) => {
                    setPurposeFilter(e.target.value);
                    setPage(0);
                  }}
                  style={styles.select}
                >
                  <option value="ALL">All Fee Purposes</option>
                  {uniquePurposes.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))}
                </select>
              </div>

              {/* Gateway Source Filter */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Gateway:</span>
                <select
                  value={gatewaySourceFilter}
                  onChange={(e) => {
                    setGatewaySourceFilter(e.target.value);
                    setPage(0);
                  }}
                  style={styles.select}
                >
                  <option value="ALL">All Gateways</option>
                  <option value="ATOM">ATOM Only</option>
                  <option value="SBI_EPAY">SBI ePay Only</option>
                </select>
              </div>

              {/* Clipboard Action Buttons */}
              <div style={{ display: 'flex', gap: '6px', marginLeft: 'auto' }}>
                <button
                  type="button"
                  style={styles.clipboardBtn}
                  onClick={handleCopyActionablePrns}
                  title="Copy PRNs of Action Needed students (for bulk candidate update)"
                >
                  {copiedType === 'prn' ? <Check size={13} color="#10b981" /> : <Copy size={13} />}
                  <span>{copiedType === 'prn' ? 'Copied PRNs!' : 'Copy Action PRNs'}</span>
                </button>
                <button
                  type="button"
                  style={styles.clipboardBtn}
                  onClick={handleCopyActionableRefs}
                  title="Copy Transaction Reference Numbers formatted for SQL IN clause"
                >
                  {copiedType === 'ref' ? <Check size={13} color="#10b981" /> : <Copy size={13} />}
                  <span>{copiedType === 'ref' ? 'Copied SQL Refs!' : 'Copy SQL Refs'}</span>
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Reconciled Data Table */}
        {reconciledRecords.length > 0 && (
          <div style={styles.tableCard}>
            <div style={styles.tableHeaderBar}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: 'var(--ink)' }}>
                Showing {filteredRecords.length} transactions {statusFilter !== 'ALL' && `(Filtered by: ${statusFilter})`}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                {/* Density Toggle */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                  <span style={{ fontSize: '11px', color: 'var(--muted)' }}>Density:</span>
                  <button
                    type="button"
                    style={{ ...styles.densityBtn, ...(tableDensity === 'compact' ? styles.densityBtnActive : {}) }}
                    onClick={() => setTableDensity('compact')}
                  >
                    Compact
                  </button>
                  <button
                    type="button"
                    style={{ ...styles.densityBtn, ...(tableDensity === 'normal' ? styles.densityBtnActive : {}) }}
                    onClick={() => setTableDensity('normal')}
                  >
                    Normal
                  </button>
                </div>

                {/* Rows per page */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                  <span style={{ fontSize: '11px', color: 'var(--muted)' }}>Rows:</span>
                  <select
                    value={pageSize}
                    onChange={(e) => {
                      setPageSize(e.target.value === 'ALL' ? 'ALL' : Number(e.target.value));
                      setPage(0);
                    }}
                    style={{ ...styles.select, padding: '2px 6px', fontSize: '11px' }}
                  >
                    <option value={25}>25</option>
                    <option value={50}>50</option>
                    <option value={100}>100</option>
                    <option value="ALL">All</option>
                  </select>
                </div>
              </div>
            </div>

            <div style={styles.tableWrapper}>
              <table style={styles.table}>
                <thead>
                  <tr style={styles.thRow}>
                    <th style={{ ...styles.th, width: '40px' }}>#</th>
                    <th style={styles.th}>Txn Reference No</th>
                    <th style={styles.th}>Student PRN (REF1)</th>
                    <th style={styles.th}>Student / Payer</th>
                    <th style={styles.th}>Purpose</th>
                    <th style={{ ...styles.th, textAlign: 'right' }}>Fee (₹)</th>
                    <th style={styles.th}>UPS Status</th>
                    <th style={styles.th}>Gateway</th>
                    <th style={styles.th}>Gateway Status</th>
                    <th style={styles.th}>Gateway Txn / Bank Ref</th>
                    <th style={styles.th}>Reconciliation Status</th>
                    <th style={styles.th}>Action / Audit Remarks</th>
                  </tr>
                </thead>
                <tbody>
                  {paginatedRows.length === 0 ? (
                    <tr>
                      <td colSpan={12} style={{ textAlign: 'center', padding: '30px', color: 'var(--muted)' }}>
                        No records match the selected filters.
                      </td>
                    </tr>
                  ) : (
                    paginatedRows.map((r, i) => {
                      const rowNum = page * (pageSize === 'ALL' ? 0 : pageSize) + i + 1;
                      const isActionNeeded = r.category === 'ACTION_NEEDED';
                      const isReconciled = r.category === 'RECONCILED';
                      const isBothFailed = r.category === 'BOTH_FAILED';

                      const rowPad = tableDensity === 'compact' ? '6px 10px' : '10px 12px';

                      return (
                        <tr
                          key={r.id}
                          style={{
                            ...styles.tr,
                            background: isActionNeeded
                              ? 'rgba(239, 68, 68, 0.05)'
                              : isReconciled
                              ? 'transparent'
                              : 'transparent'
                          }}
                        >
                          <td style={{ ...styles.td, padding: rowPad, color: 'var(--muted)', fontSize: '11px' }}>
                            {rowNum}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontFamily: 'monospace', fontWeight: 600 }}>
                            {r.refNo}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontFamily: 'monospace', color: 'var(--accent)', fontWeight: 600 }}>
                            {r.prn !== 'UNKNOWN (Gateway Only)' ? r.prn : <span style={{ color: 'var(--muted)' }}>—</span>}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontSize: '12px' }}>
                            {r.studentName || '—'}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontSize: '11.5px' }}>
                            <span style={styles.purposePill}>{r.purpose}</span>
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, textAlign: 'right', fontWeight: 700 }}>
                            <div>₹{(r.amount || r.gatewayAmount).toLocaleString()}</div>
                            {r.gatewayMatched && r.amount > 0 && r.gatewayAmount > 0 && Math.abs(r.amount - r.gatewayAmount) > 1 && (
                              <div style={{ fontSize: '10px', color: '#dc2626', fontWeight: 600 }}>
                                GW: ₹{r.gatewayAmount.toLocaleString()}
                              </div>
                            )}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad }}>
                            <span
                              style={{
                                ...styles.statusBadge,
                                ...(isSuccessStatus(r.upsStatus)
                                  ? styles.badgeSuccess
                                  : isFailedStatus(r.upsStatus)
                                  ? styles.badgeFailed
                                  : styles.badgePending)
                              }}
                            >
                              {r.upsStatus}
                            </span>
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontSize: '11.5px', fontWeight: 600 }}>
                            {r.gatewayName}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flexWrap: 'wrap' }}>
                              <span
                                style={{
                                  ...styles.statusBadge,
                                  ...(isSuccessStatus(r.gatewayStatus)
                                    ? styles.badgeSuccess
                                    : isFailedStatus(r.gatewayStatus)
                                    ? styles.badgeFailed
                                    : styles.badgeMissing)
                                }}
                              >
                                {r.gatewayStatus}
                              </span>
                              {r.gatewayName === 'ATOM' && r.reconStatus && (
                                <span
                                  style={{
                                    ...styles.statusBadge,
                                    ...(String(r.reconStatus).trim().toUpperCase() === 'RS'
                                      ? styles.badgeSuccess
                                      : styles.badgePending)
                                  }}
                                  title={r.settlementDate ? `Settled on ${r.settlementDate}` : 'ATOM Recon Status'}
                                >
                                  {r.reconStatus}
                                </span>
                              )}
                            </div>
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontSize: '11px', fontFamily: 'monospace', color: 'var(--muted)' }}>
                            <div>{r.gatewayTxnId !== '—' ? r.gatewayTxnId : ''}</div>
                            {r.gatewayBankRef !== '—' && r.gatewayBankRef !== r.gatewayTxnId && (
                              <div style={{ fontSize: '10px', color: 'var(--muted)' }}>Ref: {r.gatewayBankRef}</div>
                            )}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad }}>
                            {isActionNeeded ? (
                              <span style={{ ...styles.catBadge, background: '#ef4444', color: '#fff' }}>
                                ⚠️ Sync Fee in UPS
                              </span>
                            ) : isReconciled ? (
                              <span style={{ ...styles.catBadge, background: 'rgba(16, 185, 129, 0.15)', color: '#10b981' }}>
                                ✅ Verified Paid
                              </span>
                            ) : isBothFailed ? (
                              <span style={{ ...styles.catBadge, background: 'rgba(148, 163, 184, 0.15)', color: 'var(--muted)' }}>
                                Clean Fail
                              </span>
                            ) : r.category === 'DISCREPANCY' ? (
                              <span style={{ ...styles.catBadge, background: 'rgba(220, 38, 38, 0.15)', color: '#dc2626' }}>
                                ⚠️ Discrepancy
                              </span>
                            ) : r.category === 'MISSING_IN_UPS' ? (
                              <span style={{ ...styles.catBadge, background: 'rgba(249, 115, 22, 0.15)', color: '#ea580c' }}>
                                Missing in UPS
                              </span>
                            ) : (
                              <span style={{ ...styles.catBadge, background: 'rgba(245, 158, 11, 0.15)', color: '#f59e0b' }}>
                                Missing in Gateway
                              </span>
                            )}
                          </td>
                          <td style={{ ...styles.td, padding: rowPad, fontSize: '11.5px', maxWidth: '280px' }}>
                            <span style={{ color: isActionNeeded ? '#ef4444' : 'var(--muted)', fontWeight: isActionNeeded ? 600 : 400 }}>
                              {r.remarks}
                            </span>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Pagination Controls */}
            {pageSize !== 'ALL' && totalPages > 1 && (
              <div style={styles.paginationRow}>
                <div style={{ fontSize: '12px', color: 'var(--muted)' }}>
                  Page {page + 1} of {totalPages} ({filteredRecords.length} records)
                </div>
                <div style={{ display: 'flex', gap: '6px' }}>
                  <button
                    type="button"
                    style={{ ...styles.pageBtn, ...(page === 0 ? styles.pageBtnDisabled : {}) }}
                    onClick={() => setPage((p) => Math.max(0, p - 1))}
                    disabled={page === 0}
                  >
                    Previous
                  </button>
                  {Array.from({ length: Math.min(5, totalPages) }, (_, idx) => {
                    let pNum = page - 2 + idx;
                    if (page < 2) pNum = idx;
                    if (page > totalPages - 3) pNum = totalPages - 5 + idx;
                    if (pNum < 0 || pNum >= totalPages) return null;
                    return (
                      <button
                        key={pNum}
                        type="button"
                        style={{ ...styles.pageBtn, ...(page === pNum ? styles.pageBtnActive : {}) }}
                        onClick={() => setPage(pNum)}
                      >
                        {pNum + 1}
                      </button>
                    );
                  })}
                  <button
                    type="button"
                    style={{ ...styles.pageBtn, ...(page >= totalPages - 1 ? styles.pageBtnDisabled : {}) }}
                    onClick={() => setPage((p) => Math.min(totalPages - 1, p + 1))}
                    disabled={page >= totalPages - 1}
                  >
                    Next
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {/* Empty State Guide */}
        {reconciledRecords.length === 0 && (
          <div style={styles.emptyStateCard}>
            <CreditCard size={48} color="var(--accent)" style={{ margin: '0 auto 16px' }} />
            <h2 style={{ fontSize: '18px', fontWeight: 700, margin: '0 0 8px', color: 'var(--ink)' }}>
              Reconcile Kannur University UPS Payments against ATOM & SBI ePay
            </h2>
            <p style={{ fontSize: '13px', color: 'var(--muted)', maxWidth: '640px', margin: '0 auto 20px', lineHeight: 1.6 }}>
              Upload your <strong>UPS Report</strong> on the left and the <strong>Payment Gateway Settlement Report</strong> (from ATOM or SBI ePay) on the right.
              The engine automatically matches transaction reference numbers, identifies students whose accounts were debited but status failed in UPS, and exports instant sync files.
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '12px' }}>
              <button type="button" style={styles.demoActionBtn} onClick={handleLoadDemoData}>
                <Sparkles size={16} />
                <span>Load Sample Datasets to Explore</span>
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

const styles = {
  container: {
    minHeight: '100vh',
    background: 'var(--bg)',
    color: 'var(--ink)',
    display: 'flex',
    flexDirection: 'column',
    fontFamily: 'var(--font-family)'
  },
  header: {
    padding: '12px 24px',
    borderBottom: '1px solid var(--line)',
    background: 'var(--panel)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    zIndex: 10
  },
  headerLeft: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px'
  },
  headerRight: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px'
  },
  backLink: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    color: 'var(--muted)',
    textDecoration: 'none',
    fontSize: '13px',
    fontWeight: 500,
    padding: '5px 10px',
    borderRadius: '6px',
    border: '1px solid var(--line)'
  },
  divider: {
    width: '1px',
    height: '20px',
    background: 'var(--line)'
  },
  titleBadge: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px'
  },
  title: {
    fontSize: '16px',
    fontWeight: 700,
    margin: 0,
    color: 'var(--ink)'
  },
  badge: {
    fontSize: '11px',
    fontWeight: 600,
    background: 'rgba(23, 107, 135, 0.1)',
    color: 'var(--accent)',
    padding: '2px 8px',
    borderRadius: '12px'
  },
  demoBtn: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    background: 'rgba(99, 102, 241, 0.12)',
    color: '#6366f1',
    border: '1px solid rgba(99, 102, 241, 0.3)',
    padding: '6px 12px',
    borderRadius: '6px',
    fontSize: '12px',
    fontWeight: 600,
    cursor: 'pointer'
  },
  resetBtn: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    background: 'transparent',
    color: 'var(--muted)',
    border: '1px solid var(--line)',
    padding: '6px 12px',
    borderRadius: '6px',
    fontSize: '12px',
    fontWeight: 500,
    cursor: 'pointer'
  },
  content: {
    padding: '20px 24px',
    flex: 1,
    display: 'flex',
    flexDirection: 'column',
    gap: '16px',
    maxWidth: '1600px',
    width: '100%',
    margin: '0 auto',
    boxSizing: 'border-box'
  },
  uploadGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: '16px'
  },
  uploadCard: {
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '10px',
    padding: '16px',
    display: 'flex',
    flexDirection: 'column',
    gap: '12px'
  },
  cardHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'flex-start'
  },
  cardHeaderTitle: {
    display: 'flex',
    gap: '10px',
    alignItems: 'center'
  },
  iconBox: {
    width: '36px',
    height: '36px',
    borderRadius: '8px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center'
  },
  cardTitle: {
    fontSize: '14px',
    fontWeight: 700,
    margin: 0,
    color: 'var(--ink)'
  },
  cardSub: {
    fontSize: '11px',
    color: 'var(--muted)',
    margin: '2px 0 0'
  },
  filePill: {
    fontSize: '11px',
    fontWeight: 600,
    background: 'rgba(16, 185, 129, 0.1)',
    color: '#10b981',
    padding: '3px 8px',
    borderRadius: '6px',
    display: 'flex',
    alignItems: 'center',
    gap: '4px'
  },
  datePill: {
    fontSize: '11px',
    fontWeight: 600,
    background: 'rgba(23, 107, 135, 0.08)',
    color: 'var(--accent)',
    padding: '3px 8px',
    borderRadius: '6px',
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    border: '1px solid rgba(23, 107, 135, 0.2)'
  },
  dateSpanPill: {
    fontSize: '10px',
    fontWeight: 500,
    background: 'rgba(23, 107, 135, 0.12)',
    padding: '1px 5px',
    borderRadius: '4px'
  },
  dropZone: {
    border: '1.5px dashed var(--line)',
    borderRadius: '8px',
    padding: '16px',
    textAlign: 'center',
    position: 'relative',
    background: 'var(--bg)',
    cursor: 'pointer',
    transition: 'all 0.15s ease'
  },
  fileInput: {
    position: 'absolute',
    top: 0,
    left: 0,
    width: '100%',
    height: '100%',
    opacity: 0,
    cursor: 'pointer'
  },
  dropLabel: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    cursor: 'pointer'
  },
  sheetSelectorRow: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingTop: '6px',
    borderTop: '1px dashed var(--line)'
  },
  filesListContainer: {
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
    background: 'var(--bg)',
    borderRadius: '8px',
    border: '1px solid var(--line)',
    padding: '10px 12px'
  },
  filesListHeader: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingBottom: '6px',
    borderBottom: '1px dashed var(--line)'
  },
  filesListTitle: {
    fontSize: '11px',
    fontWeight: 700,
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
    color: 'var(--muted)'
  },
  clearAllBtn: {
    background: 'transparent',
    border: 'none',
    color: '#ef4444',
    fontSize: '11px',
    fontWeight: 600,
    cursor: 'pointer',
    padding: '2px 6px',
    borderRadius: '4px'
  },
  filesScrollList: {
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
    maxHeight: '180px',
    overflowY: 'auto'
  },
  fileChip: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '8px',
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '6px',
    padding: '6px 10px'
  },
  fileChipLeft: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    minWidth: 0,
    flex: 1
  },
  fileChipName: {
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--ink)',
    whiteSpace: 'nowrap',
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    maxWidth: '220px'
  },
  fileChipMeta: {
    fontSize: '10px',
    color: 'var(--muted)'
  },
  gatewayTag: {
    fontSize: '9.5px',
    fontWeight: 700,
    padding: '1px 6px',
    borderRadius: '4px',
    textTransform: 'uppercase',
    letterSpacing: '0.4px'
  },
  fileChipRight: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    flexShrink: 0
  },
  sheetMiniSelect: {
    fontSize: '10.5px',
    background: 'var(--bg)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    borderRadius: '4px',
    padding: '2px 4px',
    maxWidth: '110px'
  },
  fileRemoveBtn: {
    background: 'transparent',
    border: 'none',
    color: 'var(--muted)',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '4px',
    borderRadius: '4px',
    transition: 'color 0.15s ease'
  },
  gatewayControlsRow: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingTop: '6px',
    borderTop: '1px dashed var(--line)'
  },
  segmentedControl: {
    display: 'flex',
    background: 'var(--bg)',
    border: '1px solid var(--line)',
    borderRadius: '6px',
    padding: '2px'
  },
  segmentBtn: {
    background: 'transparent',
    border: 'none',
    padding: '3px 8px',
    fontSize: '11px',
    fontWeight: 500,
    color: 'var(--muted)',
    borderRadius: '4px',
    cursor: 'pointer'
  },
  segmentBtnActive: {
    background: 'var(--panel)',
    color: 'var(--ink)',
    fontWeight: 700,
    boxShadow: '0 1px 2px rgba(0,0,0,0.06)'
  },
  select: {
    background: 'var(--bg)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    borderRadius: '6px',
    padding: '4px 10px',
    fontSize: '12px',
    fontFamily: 'inherit'
  },
  statusBanner: {
    padding: '10px 16px',
    borderRadius: '8px',
    border: '1px solid var(--line)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '12px',
    background: 'var(--panel)'
  },
  status_info: {
    borderLeft: '4px solid var(--accent)'
  },
  status_success: {
    borderLeft: '4px solid #10b981'
  },
  status_warning: {
    borderLeft: '4px solid #f59e0b'
  },
  status_error: {
    borderLeft: '4px solid #ef4444'
  },
  quickExportBtn: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    background: '#ef4444',
    color: '#fff',
    border: 'none',
    padding: '5px 10px',
    borderRadius: '6px',
    fontSize: '11.5px',
    fontWeight: 600,
    cursor: 'pointer'
  },
  dateOverviewCard: {
    background: 'linear-gradient(135deg, rgba(23, 107, 135, 0.06) 0%, rgba(99, 102, 241, 0.06) 100%)',
    border: '1px solid var(--line)',
    borderRadius: '10px',
    padding: '14px 18px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '20px',
    flexWrap: 'wrap',
    boxShadow: '0 1px 3px rgba(0,0,0,0.03)'
  },
  dateOverviewLeft: {
    display: 'flex',
    alignItems: 'center',
    gap: '14px'
  },
  dateIconCircle: {
    width: '42px',
    height: '42px',
    borderRadius: '10px',
    background: 'rgba(23, 107, 135, 0.12)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0
  },
  dateOverviewHeaderRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    marginBottom: '4px'
  },
  dateOverviewTitle: {
    fontSize: '11px',
    fontWeight: 700,
    textTransform: 'uppercase',
    letterSpacing: '0.6px',
    color: 'var(--muted)'
  },
  dateOverviewBadge: {
    fontSize: '10.5px',
    fontWeight: 600,
    color: 'var(--accent)',
    background: 'rgba(23, 107, 135, 0.1)',
    padding: '1px 8px',
    borderRadius: '12px'
  },
  dateDiscrepancyBadge: {
    fontSize: '10.5px',
    fontWeight: 600,
    color: '#d97706',
    background: 'rgba(245, 158, 11, 0.15)',
    padding: '1px 8px',
    borderRadius: '12px',
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px'
  },
  dateOverviewDatesRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px'
  },
  dateEndpoint: {
    display: 'flex',
    flexDirection: 'column'
  },
  dateEndpointLabel: {
    fontSize: '9.5px',
    fontWeight: 600,
    color: 'var(--muted)',
    letterSpacing: '0.5px'
  },
  dateEndpointValue: {
    fontSize: '14px',
    fontWeight: 700,
    color: 'var(--ink)',
    fontFamily: 'monospace, system-ui'
  },
  dateArrowDivider: {
    fontSize: '14px',
    color: 'var(--muted)',
    fontWeight: 300,
    margin: '0 4px'
  },
  dateOverviewRight: {
    display: 'flex',
    alignItems: 'center',
    gap: '16px',
    background: 'var(--panel)',
    padding: '8px 14px',
    borderRadius: '8px',
    border: '1px solid var(--line)'
  },
  dateSourceBlock: {
    display: 'flex',
    flexDirection: 'column'
  },
  dateSourceLabel: {
    fontSize: '10px',
    fontWeight: 600,
    color: 'var(--muted)'
  },
  dateSourceValue: {
    fontSize: '11.5px',
    fontWeight: 600,
    color: 'var(--ink)'
  },
  dateSourceDivider: {
    width: '1px',
    height: '24px',
    background: 'var(--line)'
  },
  kpiGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(165px, 1fr))',
    gap: '12px'
  },
  kpiCard: {
    background: 'var(--panel)',
    borderRadius: '8px',
    padding: '14px',
    display: 'flex',
    flexDirection: 'column',
    justifyContent: 'space-between',
    minHeight: '100px',
    boxSizing: 'border-box'
  },
  kpiHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center'
  },
  kpiTitle: {
    fontSize: '11.5px',
    fontWeight: 600,
    color: 'var(--muted)'
  },
  kpiBody: {
    margin: '6px 0'
  },
  kpiDatePill: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px',
    fontSize: '10px',
    fontWeight: 600,
    color: 'var(--accent)',
    background: 'rgba(23, 107, 135, 0.08)',
    padding: '2px 6px',
    borderRadius: '4px',
    marginTop: '6px'
  },
  kpiFooterNote: {
    fontSize: '10px',
    color: 'var(--muted)',
    borderTop: '1px dashed var(--line)',
    paddingTop: '6px'
  },
  toolbarCard: {
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '8px',
    padding: '12px',
    display: 'flex',
    flexDirection: 'column',
    gap: '10px'
  },
  tabsRow: {
    display: 'flex',
    gap: '6px',
    borderBottom: '1px solid var(--line)',
    paddingBottom: '8px',
    overflowX: 'auto'
  },
  tabBtn: {
    background: 'transparent',
    border: 'none',
    padding: '6px 12px',
    borderRadius: '6px',
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--muted)',
    cursor: 'pointer',
    whiteSpace: 'nowrap'
  },
  tabBtnActive: {
    background: 'var(--accent)',
    color: '#fff'
  },
  tabBtnAlert: {
    background: '#ef4444',
    color: '#fff'
  },
  filterControlsRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    flexWrap: 'wrap'
  },
  searchBox: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    background: 'var(--bg)',
    border: '1px solid var(--line)',
    borderRadius: '6px',
    padding: '4px 10px',
    width: '320px'
  },
  searchInput: {
    background: 'transparent',
    border: 'none',
    outline: 'none',
    color: 'var(--ink)',
    fontSize: '12px',
    width: '100%'
  },
  clipboardBtn: {
    display: 'flex',
    alignItems: 'center',
    gap: '5px',
    background: 'var(--bg)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '5px 10px',
    borderRadius: '6px',
    fontSize: '11.5px',
    fontWeight: 600,
    cursor: 'pointer'
  },
  tableCard: {
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '8px',
    overflow: 'hidden',
    display: 'flex',
    flexDirection: 'column'
  },
  tableHeaderBar: {
    padding: '10px 16px',
    background: 'var(--panel)',
    borderBottom: '1px solid var(--line)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between'
  },
  densityBtn: {
    background: 'transparent',
    border: '1px solid var(--line)',
    padding: '2px 8px',
    borderRadius: '4px',
    fontSize: '11px',
    color: 'var(--muted)',
    cursor: 'pointer'
  },
  densityBtnActive: {
    background: 'var(--accent)',
    color: '#fff',
    borderColor: 'var(--accent)',
    fontWeight: 600
  },
  tableWrapper: {
    overflowX: 'auto',
    width: '100%'
  },
  table: {
    width: '100%',
    borderCollapse: 'collapse',
    textAlign: 'left'
  },
  thRow: {
    background: 'var(--bg)',
    borderBottom: '1px solid var(--line)'
  },
  th: {
    padding: '8px 12px',
    fontSize: '11px',
    fontWeight: 700,
    color: 'var(--muted)',
    textTransform: 'uppercase',
    letterSpacing: '0.4px',
    whiteSpace: 'nowrap'
  },
  tr: {
    borderBottom: '1px solid var(--line)',
    transition: 'background 0.1s ease'
  },
  td: {
    fontSize: '12px',
    color: 'var(--ink)',
    whiteSpace: 'nowrap'
  },
  purposePill: {
    background: 'rgba(23, 107, 135, 0.08)',
    color: 'var(--accent)',
    padding: '2px 6px',
    borderRadius: '4px',
    fontWeight: 500,
    fontSize: '11px'
  },
  statusBadge: {
    fontSize: '10.5px',
    fontWeight: 700,
    padding: '2px 7px',
    borderRadius: '10px',
    display: 'inline-block'
  },
  badgeSuccess: {
    background: 'rgba(16, 185, 129, 0.15)',
    color: '#10b981'
  },
  badgeFailed: {
    background: 'rgba(239, 68, 68, 0.15)',
    color: '#ef4444'
  },
  badgePending: {
    background: 'rgba(245, 158, 11, 0.15)',
    color: '#f59e0b'
  },
  badgeMissing: {
    background: 'rgba(148, 163, 184, 0.15)',
    color: 'var(--muted)'
  },
  catBadge: {
    fontSize: '10.5px',
    fontWeight: 700,
    padding: '3px 8px',
    borderRadius: '6px',
    display: 'inline-block'
  },
  paginationRow: {
    padding: '10px 16px',
    borderTop: '1px solid var(--line)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    background: 'var(--panel)'
  },
  pageBtn: {
    background: 'var(--bg)',
    border: '1px solid var(--line)',
    padding: '4px 10px',
    borderRadius: '4px',
    fontSize: '11px',
    color: 'var(--ink)',
    cursor: 'pointer'
  },
  pageBtnActive: {
    background: 'var(--accent)',
    color: '#fff',
    borderColor: 'var(--accent)',
    fontWeight: 700
  },
  pageBtnDisabled: {
    opacity: 0.4,
    cursor: 'not-allowed'
  },
  emptyStateCard: {
    background: 'var(--panel)',
    border: '1px dashed var(--line)',
    borderRadius: '12px',
    padding: '60px 24px',
    textAlign: 'center',
    margin: '20px 0'
  },
  demoActionBtn: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    background: 'var(--accent)',
    color: '#fff',
    border: 'none',
    padding: '10px 20px',
    borderRadius: '8px',
    fontSize: '13px',
    fontWeight: 600,
    cursor: 'pointer',
    boxShadow: '0 2px 8px rgba(23, 107, 135, 0.25)'
  }
};
