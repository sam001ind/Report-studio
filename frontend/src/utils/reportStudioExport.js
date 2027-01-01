/**
 * Report Template Studio — PDF, Styled OOXML XLSX, CSV & Batch ZIP Exporter
 * Pure ESM relative imports (.js) so Node tests can run XLSX/helpers directly.
 */
import JSZip from 'jszip';
import autoTable from 'jspdf-autotable';
import { createReportPdf, addToZip, safeFileName } from './pdf/reportPdf.js';
import { neutralizeFormulaCell } from './securityGuard.js';
import {
  PAGE_SIZES_MM,
  MARGIN_PRESETS_MM,
  DENSITY_OPTIONS,
  resolveCellValue,
  evaluateConditionalRules,
  computeSummaryRow,
  computeKpiItems,
  resolveTokens,
  computePdfColumnWidths,
  isLongNumericId
} from './reportStudioEngine.js';

// ---------------------------------------------------------------------------
// SHARED HELPERS
// ---------------------------------------------------------------------------

const hexToRgb = (hex, fallback = [15, 23, 42]) => {
  let c = String(hex || '').replace(/^#/, '').trim();
  if (c.length === 3) c = c.split('').map((x) => x + x).join('');
  if (!/^[0-9a-fA-F]{6}$/.test(c)) return fallback;
  const num = parseInt(c, 16);
  return [(num >> 16) & 255, (num >> 8) & 255, num & 255];
};

const toArgb = (hex, fallback = 'FF0F172A') => {
  let c = String(hex || '').replace(/^#/, '').trim();
  if (c.length === 3) c = c.split('').map((x) => x + x).join('');
  if (!/^[0-9a-fA-F]{6}$/.test(c)) return fallback;
  return `FF${c.toUpperCase()}`;
};

// eslint-disable-next-line no-control-regex
const CTRL_CHARS_RE = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g;

const escapeXml = (val) =>
  String(val ?? '')
    .replace(CTRL_CHARS_RE, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');

const colIndexToLetter = (index) => {
  let n = index;
  let letter = '';
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
};

const sanitizeExcelSheetName = (rawName, usedLowerSet) => {
  let base = String(rawName ?? 'Sheet')
    .replace(CTRL_CHARS_RE, '')
    .replace(/[:\\/?*[\]]/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim();
  if (!base) base = 'Sheet';
  if (base.length > 31) base = base.slice(0, 31).replace(/'$/, '');

  let candidate = base;
  let counter = 2;
  while (usedLowerSet.has(candidate.toLowerCase())) {
    const suffix = `_${counter}`;
    const trimmed = base.slice(0, 31 - suffix.length).replace(/'$/, '');
    candidate = `${trimmed}${suffix}`;
    counter += 1;
  }
  usedLowerSet.add(candidate.toLowerCase());
  return candidate;
};

const getVisibleColumns = (config) => {
  const cols = Array.isArray(config?.tableColumns) ? config.tableColumns : [];
  return cols.filter((c) => c && c.visible !== false);
};

const triggerBlobDownload = (blob, filename) => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1500);
};

// ---------------------------------------------------------------------------
// 1. PDF GENERATOR & EXPORTER
// ---------------------------------------------------------------------------

const drawPdfHeader = (doc, config, ctx, marginMm) => {
  const pageWidth = doc.internal.pageSize.getWidth();
  const logo = config.logo || {};
  const hasLogo = Boolean(logo.show && logo.src);
  const logoW = Math.max(8, Math.min(40, Number(logo.width) || 16));
  const logoH = logoW;
  let logoBottomY = marginMm;
  let textLeft = marginMm;
  let textRight = pageWidth - marginMm;

  if (hasLogo) {
    try {
      let logoX = (pageWidth - logoW) / 2;
      if (logo.position === 'left') {
        logoX = marginMm;
        textLeft = marginMm + logoW + 4;
        textRight = pageWidth - marginMm;
      } else if (logo.position === 'right') {
        logoX = pageWidth - marginMm - logoW;
        textLeft = marginMm;
        textRight = logoX - 4;
      }
      const imgFormat = /image\/jpe?g/i.test(String(logo.src)) ? 'JPEG' : 'PNG';
      doc.addImage(logo.src, imgFormat, logoX, marginMm, logoW, logoH);
      logoBottomY = marginMm + logoH;
    } catch {
      // Ignore corrupt logo data and continue generating report
    }
  }

  let textY = (hasLogo && (logo.position === 'center' || logo.position === 'top'))
    ? logoBottomY + 4
    : marginMm + 2;

  const isSideLogo = hasLogo && (logo.position === 'left' || logo.position === 'right');
  const maxTextW = Math.max(40, textRight - textLeft);

  const linesCfg = Array.isArray(config.headersList) ? config.headersList : [];
  for (const h of linesCfg) {
    const resolved = resolveTokens(h.text || '', ctx).trim();
    if (!resolved) continue;
    const style = h.bold ? (h.italic ? 'bolditalic' : 'bold') : (h.italic ? 'italic' : 'normal');
    doc.setFont(h.font || 'helvetica', style);
    const size = Math.max(7, Math.min(28, Number(h.size) || 11));
    doc.setFontSize(size);
    const [r, g, b] = hexToRgb(h.color || '#0f172a');
    doc.setTextColor(r, g, b);

    const align = h.align || 'center';
    let x = isSideLogo ? (textLeft + textRight) / 2 : pageWidth / 2;
    if (align === 'left') x = isSideLogo ? textLeft : marginMm;
    else if (align === 'right') x = isSideLogo ? textRight : pageWidth - marginMm;

    const wrapped = doc.splitTextToSize(resolved, isSideLogo ? maxTextW : pageWidth - marginMm * 2);
    doc.text(wrapped, x, textY + size * 0.35, { align });
    textY += wrapped.length * (size * 0.44) + 1.5;
  }

  let bottomY = Math.max(hasLogo ? logoBottomY : marginMm, textY);

  if (config.showHeaderDivider !== false) {
    const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');
    doc.setDrawColor(ar, ag, ab);
    doc.setLineWidth(0.5);
    doc.line(marginMm, bottomY + 1.5, pageWidth - marginMm, bottomY + 1.5);
    bottomY += 4.5;
  } else {
    bottomY += 2.5;
  }
  return bottomY;
};

const drawPdfKpiStrip = (doc, kpis, config, startY, marginMm) => {
  if (!kpis.length) return startY;
  const pageWidth = doc.internal.pageSize.getWidth();
  const printableW = pageWidth - marginMm * 2;
  const gap = 3;
  const cardW = (printableW - gap * (kpis.length - 1)) / kpis.length;
  const cardH = 14;
  const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');

  kpis.forEach((kpi, idx) => {
    const x = marginMm + idx * (cardW + gap);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.2);
    doc.roundedRect(x, startY, cardW, cardH, 1.5, 1.5, 'FD');

    doc.setFillColor(ar, ag, ab);
    doc.rect(x, startY, 1.2, cardH, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.5);
    doc.setTextColor(100, 116, 139);
    doc.text(String(kpi.label || '').toUpperCase(), x + 3.2, startY + 4.8);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(15, 23, 42);
    doc.text(String(kpi.formatted ?? ''), x + 3.2, startY + 11.2);
  });

  return startY + cardH + 4;
};

const drawPdfSignatures = (doc, config, startY, marginMm) => {
  const labels = (config.signatures?.labels || []).filter((l) => String(l || '').trim());
  if (!config.signatures?.show || labels.length === 0) return startY;

  const pageHeight = doc.internal.pageSize.getHeight();
  const pageWidth = doc.internal.pageSize.getWidth();
  const footerReserve = config.footer?.show !== false ? 14 : 6;
  let y = startY + 10;

  if (y + 20 > pageHeight - footerReserve) {
    doc.addPage();
    y = marginMm + 18;
  }

  const printableW = pageWidth - marginMm * 2;
  const gap = 10;
  const boxW = (printableW - gap * (labels.length - 1)) / labels.length;

  labels.forEach((label, idx) => {
    const x = marginMm + idx * (boxW + gap);
    doc.setDrawColor(100, 116, 139);
    doc.setLineWidth(0.25);
    doc.line(x, y + 10, x + boxW, y + 10);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(51, 65, 85);
    doc.text(String(label).trim(), x + boxW / 2, y + 14.5, { align: 'center' });
  });

  return y + 18;
};

export const buildStudioPdfDoc = (processedData, config, options = {}) => {
  const {
    scope = 'all',
    activeGroupKey = null,
    templateName = 'Report',
    sheetName = ''
  } = options;

  const pageSizeKey = PAGE_SIZES_MM[config.pageSize] ? config.pageSize : 'A4';
  const orientation = config.orientation === 'landscape' ? 'landscape' : 'portrait';
  const marginMm = MARGIN_PRESETS_MM[config.margins] ?? MARGIN_PRESETS_MM.normal;
  const density = DENSITY_OPTIONS[config.tableTheme?.density] || DENSITY_OPTIONS.normal;
  const borderStyle = config.tableTheme?.borderStyle || 'grid';
  const visibleCols = getVisibleColumns(config);

  const doc = createReportPdf(orientation === 'landscape' ? 'l' : 'p', 'mm', pageSizeKey.toLowerCase());
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const printableW = pageWidth - marginMm * 2;
  const footerReserve = config.footer?.show !== false ? 12 : 4;

  const targetKeys = scope === 'active' && activeGroupKey && processedData.groups[activeGroupKey]
    ? [activeGroupKey]
    : (processedData.groupKeys || ['All Records']);

  const colWidths = computePdfColumnWidths(visibleCols, printableW, config.autoFitColumns !== false);
  const columnStyles = {};
  visibleCols.forEach((col, i) => {
    columnStyles[i] = {
      cellWidth: colWidths[i],
      halign: col.align || 'left',
      valign: 'middle',
      fontStyle: col.bold ? 'bold' : 'normal'
    };
  });

  const [hBgR, hBgG, hBgB] = hexToRgb(config.tableTheme?.headerBg, [15, 23, 42]);
  const [hTxtR, hTxtG, hTxtB] = hexToRgb(config.tableTheme?.headerColor, [255, 255, 255]);
  const [bdrR, bdrG, bdrB] = hexToRgb(config.tableTheme?.borderColor, [203, 213, 225]);
  const [zBgR, zBgG, zBgB] = hexToRgb(config.tableTheme?.zebraBg, [248, 250, 252]);
  const [accR, accG, accB] = hexToRgb(config.tableTheme?.accentColor, [2, 132, 199]);

  const bodyFontSize = Math.max(6, Math.min(14, Number(config.tableTheme?.fontSize) || 8.5));
  const headFontSize = Math.max(6.5, Math.min(14, bodyFontSize + 0.3));
  const isGrouped = processedData.groupCol && processedData.groupCol !== 'none';
  const nowDate = new Date().toLocaleDateString('en-GB');
  const nowTime = new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });

  let cursorY = marginMm;
  let lastGroupName = 'All Records';

  targetKeys.forEach((gKey, gIdx) => {
    const groupRows = processedData.groups[gKey] || [];
    lastGroupName = gKey;
    const tokenCtx = {
      group: gKey,
      count: groupRows.length,
      totalRows: processedData.totalFilteredRows,
      date: nowDate,
      time: nowTime,
      sheet: sheetName,
      title: templateName
    };

    const startFreshPage = gIdx === 0 || config.pageBreakPerGroup !== false;
    if (gIdx > 0 && startFreshPage) {
      doc.addPage();
      cursorY = drawPdfHeader(doc, config, tokenCtx, marginMm);
    } else if (gIdx === 0) {
      cursorY = drawPdfHeader(doc, config, tokenCtx, marginMm);
    } else {
      cursorY += 7;
      if (cursorY > pageHeight - 40) {
        doc.addPage();
        cursorY = drawPdfHeader(doc, config, tokenCtx, marginMm);
      }
    }

    if (config.kpiCards?.show && (gIdx === 0 || startFreshPage)) {
      const kpis = computeKpiItems(groupRows, isGrouped ? [gKey] : targetKeys, config, visibleCols);
      cursorY = drawPdfKpiStrip(doc, kpis, config, cursorY, marginMm);
    }

    if (isGrouped && config.showGroupBanner !== false) {
      doc.setFillColor(241, 245, 249);
      doc.rect(marginMm, cursorY, printableW, 7.5, 'F');
      doc.setFillColor(accR, accG, accB);
      doc.rect(marginMm, cursorY, 1.5, 7.5, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(15, 23, 42);
      doc.text(`${processedData.groupCol}: ${gKey}`, marginMm + 3.5, cursorY + 5);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      doc.text(`${groupRows.length} record${groupRows.length === 1 ? '' : 's'}`, pageWidth - marginMm - 2.5, cursorY + 5, { align: 'right' });
      cursorY += 9.5;
    }

    const condStylesMap = new Map();
    const body = groupRows.map((row, rIdx) =>
      visibleCols.map((col, cIdx) => {
        const res = resolveCellValue(row, col, rIdx);
        const hit = evaluateConditionalRules(res, col, config.conditionalRules);
        if (hit) condStylesMap.set(`${rIdx}:${cIdx}`, hit);
        return res.formatted;
      })
    );

    const summary = computeSummaryRow(groupRows, visibleCols);
    const summaryRowIndex = summary.hasSummaryRow ? body.length : -1;
    if (summary.hasSummaryRow) {
      body.push(summary.cells.map((c) => c.formatted));
    }

    const tableTheme = borderStyle === 'grid' ? 'grid' : 'plain';

    autoTable(doc, {
      startY: cursorY,
      margin: { left: marginMm, right: marginMm, top: marginMm, bottom: marginMm + footerReserve },
      head: [visibleCols.map((c) => c.label)],
      body,
      theme: tableTheme,
      showHead: 'everyPage',
      styles: {
        font: 'helvetica',
        fontSize: bodyFontSize,
        valign: 'middle',
        cellPadding: density.pdfPadding,
        textColor: [15, 23, 42],
        lineColor: [bdrR, bdrG, bdrB],
        lineWidth: borderStyle === 'minimal' ? 0 : 0.2,
        overflow: 'linebreak'
      },
      headStyles: {
        fillColor: [hBgR, hBgG, hBgB],
        textColor: [hTxtR, hTxtG, hTxtB],
        fontStyle: 'bold',
        halign: 'center',
        valign: 'middle',
        fontSize: headFontSize,
        lineColor: [bdrR, bdrG, bdrB],
        lineWidth: borderStyle === 'minimal' ? 0 : 0.25
      },
      alternateRowStyles: config.tableTheme?.zebra !== false ? { fillColor: [zBgR, zBgG, zBgB] } : undefined,
      columnStyles,
      didParseCell: (data) => {
        if (data.section !== 'body') return;
        if (borderStyle === 'horizontal') {
          data.cell.styles.lineWidth = { bottom: 0.2, top: 0, left: 0, right: 0 };
        }
        if (data.row.index === summaryRowIndex) {
          data.cell.styles.fillColor = [226, 232, 240];
          data.cell.styles.textColor = [15, 23, 42];
          data.cell.styles.fontStyle = 'bold';
          data.cell.styles.lineWidth = { top: 0.45, bottom: 0.45, left: borderStyle === 'grid' ? 0.2 : 0, right: borderStyle === 'grid' ? 0.2 : 0 };
          return;
        }
        const hit = condStylesMap.get(`${data.row.index}:${data.column.index}`);
        if (hit) {
          data.cell.styles.fillColor = hexToRgb(hit.bg, [254, 243, 199]);
          data.cell.styles.textColor = hexToRgb(hit.color, [146, 64, 14]);
          if (hit.bold) data.cell.styles.fontStyle = 'bold';
        }
      }
    });

    cursorY = (doc.lastAutoTable?.finalY || cursorY) + 3;

    if (config.showTotalCount !== false) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(71, 85, 105);
      doc.text(
        `Total Records: ${groupRows.length.toLocaleString('en-IN')}${isGrouped ? ` (${gKey})` : ''}`,
        pageWidth - marginMm,
        cursorY + 2,
        { align: 'right' }
      );
      cursorY += 5;
    }

    if (startFreshPage || gIdx === targetKeys.length - 1) {
      cursorY = drawPdfSignatures(doc, config, cursorY, marginMm);
    }
  });

  // Two-pass repeating footer on every page
  if (config.footer?.show !== false) {
    const totalPages = doc.internal.getNumberOfPages();
    const footY = pageHeight - 7;
    const footerCtx = {
      group: scope === 'active' ? lastGroupName : (isGrouped ? 'All Groups' : 'All Records'),
      count: processedData.totalFilteredRows,
      totalRows: processedData.totalFilteredRows,
      date: nowDate,
      time: nowTime,
      sheet: sheetName,
      title: templateName
    };
    const leftText = resolveTokens(config.footer?.leftText || '', footerCtx).trim();

    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.2);
      doc.line(marginMm, footY - 4, pageWidth - marginMm, footY - 4);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      if (leftText) {
        doc.text(leftText, marginMm, footY);
      }
      if (config.footer?.showDate !== false) {
        doc.text(`Generated: ${nowDate} ${nowTime}`, pageWidth / 2, footY, { align: 'center' });
      }
      if (config.footer?.showPageNumbers !== false) {
        doc.text(`Page ${p} of ${totalPages}`, pageWidth - marginMm, footY, { align: 'right' });
      }
    }
  }

  return doc;
};

export const exportStudioPdf = (processedData, config, options = {}) => {
  const doc = buildStudioPdfDoc(processedData, config, options);
  const safeBase = safeFileName(options.templateName || 'Report');
  const suffix = options.scope === 'active' && options.activeGroupKey && options.activeGroupKey !== 'All Records'
    ? `_${safeFileName(options.activeGroupKey).slice(0, 32)}`
    : '_Master';
  doc.save(`${safeBase}${suffix}.pdf`);
  return doc;
};

// ---------------------------------------------------------------------------
// 2. STYLED OOXML EXCEL (.XLSX) BUILDER & EXPORTER
// ---------------------------------------------------------------------------

const createOoxmlStyleRegistry = (config) => {
  const fonts = ['<font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>'];
  const fontIndexMap = new Map();
  const addFont = ({ size = 10, bold = false, italic = false, color = '#0f172a', name = 'Calibri' }) => {
    const argb = toArgb(color, 'FF0F172A');
    const key = `${size}|${bold ? 1 : 0}|${italic ? 1 : 0}|${argb}|${name}`;
    if (fontIndexMap.has(key)) return fontIndexMap.get(key);
    const id = fonts.length;
    fonts.push(
      `<font>` +
      `${bold ? '<b/>' : ''}` +
      `${italic ? '<i/>' : ''}` +
      `<sz val="${size}"/>` +
      `<color rgb="${argb}"/>` +
      `<name val="${escapeXml(name)}"/>` +
      `</font>`
    );
    fontIndexMap.set(key, id);
    return id;
  };

  // OOXML requires fills[0] = none, fills[1] = gray125
  const fills = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>'
  ];
  const fillIndexMap = new Map();
  const addFill = (hex) => {
    if (!hex) return 0;
    const argb = toArgb(hex, 'FFFFFFFF');
    if (fillIndexMap.has(argb)) return fillIndexMap.get(argb);
    const id = fills.length;
    fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/><bgColor indexed="64"/></patternFill></fill>`);
    fillIndexMap.set(argb, id);
    return id;
  };

  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderIndexMap = new Map();
  const addBorder = ({ style = 'grid', color = '#cbd5e1', topStyle = null, bottomStyle = null }) => {
    const argb = toArgb(color, 'FFCBD5E1');
    const key = `${style}|${argb}|${topStyle || ''}|${bottomStyle || ''}`;
    if (borderIndexMap.has(key)) return borderIndexMap.get(key);
    const id = borders.length;
    const side = (tag, lineStyle) =>
      lineStyle ? `<${tag} style="${lineStyle}"><color rgb="${argb}"/></${tag}>` : `<${tag}/>`;
    let xml;
    if (topStyle || bottomStyle) {
      const sideStyle = style === 'grid' ? 'thin' : null;
      xml = `<border>${side('left', sideStyle)}${side('right', sideStyle)}${side('top', topStyle)}${side('bottom', bottomStyle)}<diagonal/></border>`;
    } else if (style === 'grid') {
      xml = `<border>${side('left', 'thin')}${side('right', 'thin')}${side('top', 'thin')}${side('bottom', 'thin')}<diagonal/></border>`;
    } else if (style === 'horizontal') {
      xml = `<border><left/><right/><top/>${side('bottom', 'thin')}<diagonal/></border>`;
    } else {
      xml = '<border><left/><right/><top/><bottom/><diagonal/></border>';
    }
    borders.push(xml);
    borderIndexMap.set(key, id);
    return id;
  };

  const customNumFmts = [
    { id: 164, code: '#,##0' },
    { id: 165, code: '#,##0.00' },
    { id: 166, code: '"\u20B9"#,##0.00' },
    { id: 167, code: '"$"#,##0.00' },
    { id: 168, code: '0.00%' }
  ];

  const formatToNumFmtId = (format) => {
    if (format === 'text') return 49; // '@' built-in text
    if (format === 'integer') return 164;
    if (format === 'decimal2') return 165;
    if (format === 'currency_inr') return 166;
    if (format === 'currency_usd') return 167;
    if (format === 'percent') return 168;
    return 0;
  };

  const cellXfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfIndexMap = new Map();
  const addXf = ({ fontId = 0, fillId = 0, borderId = 0, numFmtId = 0, align = 'left', valign = 'center', wrap = true }) => {
    const key = `${fontId}|${fillId}|${borderId}|${numFmtId}|${align}|${valign}|${wrap ? 1 : 0}`;
    if (xfIndexMap.has(key)) return xfIndexMap.get(key);
    const id = cellXfs.length;
    cellXfs.push(
      `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0" ` +
      `applyNumberFormat="${numFmtId > 0 ? 1 : 0}" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">` +
      `<alignment horizontal="${align}" vertical="${valign}" wrapText="${wrap ? 1 : 0}"/>` +
      `</xf>`
    );
    xfIndexMap.set(key, id);
    return id;
  };

  const borderStyle = config.tableTheme?.borderStyle || 'grid';
  const borderColor = config.tableTheme?.borderColor || '#cbd5e1';
  const bodySize = Math.max(8, Math.min(14, Math.round((Number(config.tableTheme?.fontSize) || 9) * 1.1)));

  const tableHeaderStyle = addXf({
    fontId: addFont({ size: bodySize, bold: true, color: config.tableTheme?.headerColor || '#ffffff' }),
    fillId: addFill(config.tableTheme?.headerBg || '#0f172a'),
    borderId: addBorder({ style: borderStyle === 'minimal' ? 'horizontal' : 'grid', color: borderColor }),
    align: 'center',
    wrap: true
  });

  const groupBannerStyle = addXf({
    fontId: addFont({ size: bodySize + 1, bold: true, color: '#0f172a' }),
    fillId: addFill('#e2e8f0'),
    borderId: addBorder({ style: 'horizontal', color: config.tableTheme?.accentColor || '#0284c7', topStyle: 'thin', bottomStyle: 'medium' }),
    align: 'left',
    wrap: true
  });

  const kpiLabelStyle = addXf({
    fontId: addFont({ size: 8.5, bold: true, color: '#64748b' }),
    fillId: addFill('#f8fafc'),
    borderId: addBorder({ style: 'grid', color: '#cbd5e1' }),
    align: 'center'
  });

  const kpiValueStyle = addXf({
    fontId: addFont({ size: 12, bold: true, color: config.tableTheme?.accentColor || '#0284c7' }),
    fillId: addFill('#f8fafc'),
    borderId: addBorder({ style: 'grid', color: '#cbd5e1' }),
    align: 'center'
  });

  const signatureStyle = addXf({
    fontId: addFont({ size: 9.5, bold: true, color: '#334155' }),
    fillId: 0,
    borderId: addBorder({ style: 'minimal', color: '#64748b', topStyle: 'thin' }),
    align: 'center'
  });

  const getHeaderLineStyle = (h) =>
    addXf({
      fontId: addFont({ size: Math.max(8, Math.min(24, Number(h.size) || 11)), bold: !!h.bold, italic: !!h.italic, color: h.color || '#0f172a' }),
      fillId: 0,
      borderId: 0,
      align: h.align || 'center',
      wrap: true
    });

  const getBodyCellStyle = ({ col, zebra, condHit, forceText }) => {
    const numFmtId = forceText ? 49 : formatToNumFmtId(col.format);
    const fillHex = condHit ? condHit.bg : (zebra ? (config.tableTheme?.zebraBg || '#f8fafc') : null);
    const textHex = condHit ? condHit.color : '#0f172a';
    const isBold = condHit ? Boolean(condHit.bold || col.bold) : Boolean(col.bold);
    return addXf({
      fontId: addFont({ size: bodySize, bold: isBold, color: textHex }),
      fillId: fillHex ? addFill(fillHex) : 0,
      borderId: addBorder({ style: borderStyle, color: borderColor }),
      numFmtId,
      align: col.align || 'left',
      wrap: true
    });
  };

  const getSummaryCellStyle = (col, isNumeric) =>
    addXf({
      fontId: addFont({ size: bodySize, bold: true, color: '#0f172a' }),
      fillId: addFill('#e2e8f0'),
      borderId: addBorder({ style: borderStyle, color: '#64748b', topStyle: 'thin', bottomStyle: 'double' }),
      numFmtId: isNumeric ? formatToNumFmtId(col.format === 'auto' ? 'decimal2' : col.format) : 0,
      align: isNumeric ? 'right' : (col.align || 'left'),
      wrap: true
    });

  const buildXml = () =>
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<numFmts count="${customNumFmts.length}">` +
    customNumFmts.map((nf) => `<numFmt numFmtId="${nf.id}" formatCode="${escapeXml(nf.code)}"/>`).join('') +
    '</numFmts>' +
    `<fonts count="${fonts.length}">${fonts.join('')}</fonts>` +
    `<fills count="${fills.length}">${fills.join('')}</fills>` +
    `<borders count="${borders.length}">${borders.join('')}</borders>` +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${cellXfs.length}">${cellXfs.join('')}</cellXfs>` +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>';

  return {
    tableHeaderStyle,
    groupBannerStyle,
    kpiLabelStyle,
    kpiValueStyle,
    signatureStyle,
    getHeaderLineStyle,
    getBodyCellStyle,
    getSummaryCellStyle,
    buildXml
  };
};

const createSharedStrings = () => {
  const list = [];
  const map = new Map();
  const intern = (raw) => {
    const str = String(raw ?? '').replace(CTRL_CHARS_RE, '');
    if (map.has(str)) return map.get(str);
    const id = list.length;
    list.push(str);
    map.set(str, id);
    return id;
  };
  const buildXml = () =>
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${list.length}" uniqueCount="${list.length}">` +
    list.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('') +
    '</sst>';
  return { intern, buildXml };
};

const makeStringCell = (ref, val, styleId, sst) => {
  const safe = neutralizeFormulaCell(val);
  const idx = sst.intern(safe);
  return `<c r="${ref}" t="s" s="${styleId}"><v>${idx}</v></c>`;
};

const makeNumberCell = (ref, num, styleId) =>
  `<c r="${ref}" s="${styleId}"><v>${num}</v></c>`;

const makeFormulaCell = (ref, formula, cachedVal, styleId) => {
  if (typeof cachedVal === 'number' && Number.isFinite(cachedVal)) {
    return `<c r="${ref}" s="${styleId}"><f>${escapeXml(formula)}</f><v>${cachedVal}</v></c>`;
  }
  return `<c r="${ref}" s="${styleId}"><f>${escapeXml(formula)}</f></c>`;
};

const buildWorksheetXml = ({
  rowsXml,
  colWidths,
  merges,
  freezeRow,
  autoFilterRef,
  orientation,
  paperSize,
  rowCount,
  colCount
}) => {
  const lastCol = colIndexToLetter(Math.max(0, colCount - 1));
  const dimRef = `A1:${lastCol}${Math.max(1, rowCount)}`;
  const colsXml = colWidths.length > 0
    ? '<cols>' + colWidths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>'
    : '';
  const paneXml = freezeRow > 0
    ? `<pane ySplit="${freezeRow}" topLeftCell="A${freezeRow + 1}" activePane="bottomLeft" state="frozen"/>`
    : '';
  const autoFilterXml = autoFilterRef ? `<autoFilter ref="${autoFilterRef}"/>` : '';
  const mergeXml = merges.length > 0
    ? `<mergeCells count="${merges.length}">` + merges.map((m) => `<mergeCell ref="${m}"/>`).join('') + '</mergeCells>'
    : '';

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
    `<dimension ref="${dimRef}"/>` +
    `<sheetViews><sheetView workbookViewId="0">${paneXml}</sheetView></sheetViews>` +
    '<sheetFormatPr defaultRowHeight="18"/>' +
    colsXml +
    `<sheetData>${rowsXml.join('')}</sheetData>` +
    autoFilterXml +
    mergeXml +
    '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>' +
    `<pageSetup orientation="${orientation}" paperSize="${paperSize}" fitToWidth="1" fitToHeight="0"/>` +
    '</worksheet>'
  );
};

const buildSummaryFormulaForRange = (agg, colLetter, startRow, endRow) => {
  const range = `${colLetter}${startRow}:${colLetter}${endRow}`;
  if (agg === 'sum') return `SUM(${range})`;
  if (agg === 'avg') return `AVERAGE(${range})`;
  if (agg === 'count') return `COUNTA(${range})`;
  if (agg === 'min') return `MIN(${range})`;
  if (agg === 'max') return `MAX(${range})`;
  return null;
};

/**
 * Generates a styled OOXML `.xlsx` binary (`Uint8Array` or `Blob`).
 */
export const buildStudioXlsxBytes = async (processedData, config, options = {}) => {
  const {
    mode = config.excelGroupMode || 'separate_sheets',
    activeGroupKey = null,
    templateName = 'Report',
    sheetName: sourceSheetName = '',
    outputType = 'uint8array'
  } = options;

  const visibleCols = getVisibleColumns(config);
  const colCount = Math.max(1, visibleCols.length);
  const lastColLetter = colIndexToLetter(colCount - 1);
  const styles = createOoxmlStyleRegistry(config);
  const sst = createSharedStrings();
  const pageSizeObj = PAGE_SIZES_MM[config.pageSize] || PAGE_SIZES_MM.A4;
  const orientation = config.orientation === 'landscape' ? 'landscape' : 'portrait';
  const density = DENSITY_OPTIONS[config.tableTheme?.density] || DENSITY_OPTIONS.normal;
  const isGrouped = processedData.groupCol && processedData.groupCol !== 'none';
  const nowDate = new Date().toLocaleDateString('en-GB');
  const nowTime = new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });

  const usedSheetNames = new Set();
  const sheetEntries = []; // { name, xml, printTitleRow }

  const appendHeaderAndKpi = (rowsXml, merges, tokenCtx, targetRows) => {
    let r = 1;
    (config.headersList || []).forEach((h) => {
      const text = resolveTokens(h.text || '', tokenCtx).trim();
      if (!text) return;
      const st = styles.getHeaderLineStyle(h);
      const ht = Math.max(18, Math.round((Number(h.size) || 11) * 1.7));
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${makeStringCell(`A${r}`, text, st, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    });

    if (config.kpiCards?.show && targetRows.length >= 0) {
      const kpis = computeKpiItems(targetRows, isGrouped ? [tokenCtx.group] : processedData.groupKeys, config, visibleCols);
      if (kpis.length > 0 && colCount >= kpis.length) {
        rowsXml.push(`<row r="${r}" ht="8" customHeight="1"/>`);
        r += 1;
        const labelCells = [];
        const valCells = [];
        const span = Math.floor(colCount / kpis.length);
        kpis.forEach((kpi, idx) => {
          const startC = idx * span;
          const endC = idx === kpis.length - 1 ? colCount - 1 : (startC + span - 1);
          const sLet = colIndexToLetter(startC);
          const eLet = colIndexToLetter(endC);
          labelCells.push(makeStringCell(`${sLet}${r}`, kpi.label.toUpperCase(), styles.kpiLabelStyle, sst));
          valCells.push(makeStringCell(`${sLet}${r + 1}`, kpi.formatted, styles.kpiValueStyle, sst));
          if (endC > startC) {
            merges.push(`${sLet}${r}:${eLet}${r}`);
            merges.push(`${sLet}${r + 1}:${eLet}${r + 1}`);
          }
        });
        rowsXml.push(`<row r="${r}" ht="15" customHeight="1">${labelCells.join('')}</row>`);
        rowsXml.push(`<row r="${r + 1}" ht="20" customHeight="1">${valCells.join('')}</row>`);
        r += 2;
      }
    }

    rowsXml.push(`<row r="${r}" ht="8" customHeight="1"/>`);
    return r + 1;
  };

  const appendSignatures = (rowsXml, merges, startRow) => {
    const labels = (config.signatures?.labels || []).filter((l) => String(l || '').trim());
    if (!config.signatures?.show || labels.length === 0) return startRow;
    let r = startRow + 2;
    const span = Math.max(1, Math.floor(colCount / labels.length));
    const cells = [];
    labels.forEach((label, idx) => {
      const startC = idx * span;
      if (startC >= colCount) return;
      const endC = idx === labels.length - 1 ? colCount - 1 : Math.min(colCount - 1, startC + span - 1);
      const sLet = colIndexToLetter(startC);
      const eLet = colIndexToLetter(endC);
      cells.push(makeStringCell(`${sLet}${r}`, String(label).trim(), styles.signatureStyle, sst));
      if (endC > startC) merges.push(`${sLet}${r}:${eLet}${r}`);
    });
    rowsXml.push(`<row r="${r}" ht="18" customHeight="1">${cells.join('')}</row>`);
    return r + 1;
  };

  const buildStandardSheet = (tabTitle, groupKeyLabel, groupRows) => {
    const name = sanitizeExcelSheetName(tabTitle, usedSheetNames);
    const rowsXml = [];
    const merges = [];
    const tokenCtx = {
      group: groupKeyLabel || 'All Records',
      count: groupRows.length,
      totalRows: processedData.totalFilteredRows,
      date: nowDate,
      time: nowTime,
      sheet: sourceSheetName,
      title: templateName
    };

    let r = appendHeaderAndKpi(rowsXml, merges, tokenCtx, groupRows);

    if (isGrouped && config.showGroupBanner !== false && groupKeyLabel && groupKeyLabel !== 'All Records') {
      rowsXml.push(`<row r="${r}" ht="20" customHeight="1">${makeStringCell(`A${r}`, `${processedData.groupCol}: ${groupKeyLabel} (${groupRows.length} records)`, styles.groupBannerStyle, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    }

    const headerRowNum = r;
    const headerCells = visibleCols.map((col, cIdx) =>
      makeStringCell(`${colIndexToLetter(cIdx)}${r}`, col.label, styles.tableHeaderStyle, sst)
    );
    rowsXml.push(`<row r="${r}" ht="24" customHeight="1">${headerCells.join('')}</row>`);
    r += 1;

    const dataStartRow = r;
    const maxCharLens = visibleCols.map((c) => Math.max(10, String(c.label || '').length + 3));

    groupRows.forEach((row, rIdx) => {
      const zebra = config.tableTheme?.zebra !== false && rIdx % 2 === 1;
      const cells = visibleCols.map((col, cIdx) => {
        const res = resolveCellValue(row, col, rIdx);
        const condHit = evaluateConditionalRules(res, col, config.conditionalRules);
        const forceText = col.format === 'text' || isLongNumericId(res.raw);
        const st = styles.getBodyCellStyle({ col, zebra, condHit, forceText });
        const ref = `${colIndexToLetter(cIdx)}${r}`;

        const displayLen = String(res.formatted ?? '').length;
        if (displayLen > maxCharLens[cIdx]) maxCharLens[cIdx] = Math.min(48, displayLen + 2);

        if (!forceText && res.isNumber && Number.isFinite(res.numericValue) && col.kind !== 'slNo') {
          return makeNumberCell(ref, res.numericValue, st);
        }
        if (col.kind === 'slNo' && Number.isFinite(res.numericValue)) {
          return makeNumberCell(ref, res.numericValue, st);
        }
        return makeStringCell(ref, res.raw !== '' && res.isNumber ? res.raw : (col.format === 'upper' || col.format === 'title' || col.format === 'date_dmy' ? res.formatted : (res.raw ?? '')), st, sst);
      });
      rowsXml.push(`<row r="${r}" ht="${density.excelRowHeight}" customHeight="1">${cells.join('')}</row>`);
      r += 1;
    });

    const dataEndRow = r - 1;
    const summary = computeSummaryRow(groupRows, visibleCols);
    if (summary.hasSummaryRow && groupRows.length > 0) {
      const sumCells = visibleCols.map((col, cIdx) => {
        const cellInfo = summary.cells[cIdx];
        const colLetter = colIndexToLetter(cIdx);
        const ref = `${colLetter}${r}`;
        const formula = buildSummaryFormulaForRange(cellInfo.agg, colLetter, dataStartRow, dataEndRow);
        if (formula) {
          const st = styles.getSummaryCellStyle(col, true);
          return makeFormulaCell(ref, formula, cellInfo.value, st);
        }
        const st = styles.getSummaryCellStyle(col, false);
        return makeStringCell(ref, cellInfo.formatted || '', st, sst);
      });
      rowsXml.push(`<row r="${r}" ht="21" customHeight="1">${sumCells.join('')}</row>`);
      r += 1;
    }

    r = appendSignatures(rowsXml, merges, r);

    const colWidths = maxCharLens.map((len, i) => Math.max(visibleCols[i].kind === 'slNo' ? 8 : 12, Math.min(50, len + 2)));
    const autoFilterRef = groupRows.length > 0 ? `A${headerRowNum}:${lastColLetter}${Math.max(headerRowNum, dataEndRow)}` : '';

    const xml = buildWorksheetXml({
      rowsXml,
      colWidths,
      merges,
      freezeRow: headerRowNum,
      autoFilterRef,
      orientation,
      paperSize: pageSizeObj.excelPaperSize,
      rowCount: r,
      colCount
    });
    sheetEntries.push({ name, xml, printTitleRow: headerRowNum });
  };

  const buildSummaryIndexSheet = () => {
    const name = sanitizeExcelSheetName('Summary_Index', usedSheetNames);
    const numCols = visibleCols.filter((c) => c.summary === 'sum' || c.summary === 'avg');
    const idxHeaders = [processedData.groupCol || 'Group', 'Record Count', ...numCols.map((c) => `${c.summary.toUpperCase()} of ${c.label}`)];
    const idxCount = idxHeaders.length;
    const lastLet = colIndexToLetter(idxCount - 1);
    const rowsXml = [];
    const merges = [];

    rowsXml.push(`<row r="1" ht="26" customHeight="1">${makeStringCell('A1', `${templateName} — Overview Summary`, styles.getHeaderLineStyle({ size: 14, bold: true, color: '#0f172a', align: 'center' }), sst)}</row>`);
    if (idxCount > 1) merges.push(`A1:${lastLet}1`);
    rowsXml.push(`<row r="2" ht="18" customHeight="1">${makeStringCell('A2', `Grouped by ${processedData.groupCol} • ${processedData.groupKeys.length} Groups • ${processedData.totalFilteredRows} Total Records • ${nowDate}`, styles.getHeaderLineStyle({ size: 9.5, italic: false, color: '#475569', align: 'center' }), sst)}</row>`);
    if (idxCount > 1) merges.push(`A2:${lastLet}2`);
    rowsXml.push('<row r="3" ht="8" customHeight="1"/>');

    rowsXml.push(
      `<row r="4" ht="24" customHeight="1">` +
      idxHeaders.map((h, i) => makeStringCell(`${colIndexToLetter(i)}4`, h, styles.tableHeaderStyle, sst)).join('') +
      '</row>'
    );

    let r = 5;
    const widths = idxHeaders.map((h) => Math.max(14, h.length + 4));
    processedData.groupKeys.forEach((gKey, gIdx) => {
      const gRows = processedData.groups[gKey] || [];
      const zebra = gIdx % 2 === 1;
      const gLen = gKey.length + 3;
      if (gLen > widths[0]) widths[0] = Math.min(48, gLen);

      const cells = [
        makeStringCell(`A${r}`, gKey, styles.getBodyCellStyle({ col: { format: 'text', align: 'left', bold: true }, zebra }), sst),
        makeNumberCell(`B${r}`, gRows.length, styles.getBodyCellStyle({ col: { format: 'integer', align: 'right' }, zebra }))
      ];
      numCols.forEach((nc, i) => {
        const nums = gRows.map((row, ri) => resolveCellValue(row, nc, ri).numericValue).filter(Number.isFinite);
        let val = 0;
        if (nums.length > 0) {
          val = nc.summary === 'avg' ? nums.reduce((a, b) => a + b, 0) / nums.length : nums.reduce((a, b) => a + b, 0);
        }
        val = Math.round(val * 100) / 100;
        cells.push(makeNumberCell(`${colIndexToLetter(i + 2)}${r}`, val, styles.getBodyCellStyle({ col: { format: nc.format === 'auto' ? 'decimal2' : nc.format, align: 'right' }, zebra })));
      });
      rowsXml.push(`<row r="${r}" ht="19" customHeight="1">${cells.join('')}</row>`);
      r += 1;
    });

    const dataEnd = r - 1;
    if (processedData.groupKeys.length > 0) {
      const totCells = [
        makeStringCell(`A${r}`, 'GRAND TOTAL', styles.getSummaryCellStyle({ align: 'left' }, false), sst),
        makeFormulaCell(`B${r}`, `SUM(B5:B${dataEnd})`, processedData.totalFilteredRows, styles.getSummaryCellStyle({ format: 'integer', align: 'right' }, true))
      ];
      numCols.forEach((nc, i) => {
        const letC = colIndexToLetter(i + 2);
        const fn = nc.summary === 'avg' ? 'AVERAGE' : 'SUM';
        totCells.push(makeFormulaCell(`${letC}${r}`, `${fn}(${letC}5:${letC}${dataEnd})`, null, styles.getSummaryCellStyle({ format: nc.format === 'auto' ? 'decimal2' : nc.format, align: 'right' }, true)));
      });
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${totCells.join('')}</row>`);
      r += 1;
    }

    const xml = buildWorksheetXml({
      rowsXml,
      colWidths: widths,
      merges,
      freezeRow: 4,
      autoFilterRef: processedData.groupKeys.length > 0 ? `A4:${lastLet}${dataEnd}` : '',
      orientation,
      paperSize: pageSizeObj.excelPaperSize,
      rowCount: r,
      colCount: idxCount
    });
    sheetEntries.push({ name, xml, printTitleRow: 4 });
  };

  const buildSingleStackedSheet = () => {
    const name = sanitizeExcelSheetName('Consolidated_Report', usedSheetNames);
    const rowsXml = [];
    const merges = [];
    const tokenCtx = {
      group: 'All Groups',
      count: processedData.totalFilteredRows,
      totalRows: processedData.totalFilteredRows,
      date: nowDate,
      time: nowTime,
      sheet: sourceSheetName,
      title: templateName
    };
    let r = appendHeaderAndKpi(rowsXml, merges, tokenCtx, processedData.flatRows);
    const headerRowNum = r;
    rowsXml.push(
      `<row r="${r}" ht="24" customHeight="1">` +
      visibleCols.map((col, cIdx) => makeStringCell(`${colIndexToLetter(cIdx)}${r}`, col.label, styles.tableHeaderStyle, sst)).join('') +
      '</row>'
    );
    r += 1;

    const maxCharLens = visibleCols.map((c) => Math.max(10, String(c.label || '').length + 3));
    const subtotalRowNums = [];

    processedData.groupKeys.forEach((gKey) => {
      const gRows = processedData.groups[gKey] || [];
      rowsXml.push(`<row r="${r}" ht="20" customHeight="1">${makeStringCell(`A${r}`, `${processedData.groupCol}: ${gKey} (${gRows.length} records)`, styles.groupBannerStyle, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;

      const gStart = r;
      gRows.forEach((row, rIdx) => {
        const zebra = config.tableTheme?.zebra !== false && rIdx % 2 === 1;
        const cells = visibleCols.map((col, cIdx) => {
          const res = resolveCellValue(row, col, rIdx);
          const condHit = evaluateConditionalRules(res, col, config.conditionalRules);
          const forceText = col.format === 'text' || isLongNumericId(res.raw);
          const st = styles.getBodyCellStyle({ col, zebra, condHit, forceText });
          const ref = `${colIndexToLetter(cIdx)}${r}`;
          const len = String(res.formatted ?? '').length;
          if (len > maxCharLens[cIdx]) maxCharLens[cIdx] = Math.min(48, len + 2);
          if (!forceText && res.isNumber && Number.isFinite(res.numericValue) && col.kind !== 'slNo') {
            return makeNumberCell(ref, res.numericValue, st);
          }
          if (col.kind === 'slNo' && Number.isFinite(res.numericValue)) {
            return makeNumberCell(ref, res.numericValue, st);
          }
          return makeStringCell(ref, res.raw ?? '', st, sst);
        });
        rowsXml.push(`<row r="${r}" ht="${density.excelRowHeight}" customHeight="1">${cells.join('')}</row>`);
        r += 1;
      });
      const gEnd = r - 1;

      const sub = computeSummaryRow(gRows, visibleCols);
      if (sub.hasSummaryRow && gRows.length > 0) {
        const cells = visibleCols.map((col, cIdx) => {
          const info = sub.cells[cIdx];
          const letC = colIndexToLetter(cIdx);
          const formula = buildSummaryFormulaForRange(info.agg, letC, gStart, gEnd);
          if (formula) {
            return makeFormulaCell(`${letC}${r}`, formula, info.value, styles.getSummaryCellStyle(col, true));
          }
          const lbl = info.agg === 'label' ? `Subtotal (${gKey})` : info.formatted;
          return makeStringCell(`${letC}${r}`, lbl, styles.getSummaryCellStyle(col, false), sst);
        });
        rowsXml.push(`<row r="${r}" ht="20" customHeight="1">${cells.join('')}</row>`);
        subtotalRowNums.push(r);
        r += 1;
      }
      rowsXml.push(`<row r="${r}" ht="6" customHeight="1"/>`);
      r += 1;
    });

    const grand = computeSummaryRow(processedData.flatRows, visibleCols);
    if (grand.hasSummaryRow && subtotalRowNums.length > 0) {
      const cells = visibleCols.map((col, cIdx) => {
        const info = grand.cells[cIdx];
        const letC = colIndexToLetter(cIdx);
        if (info.agg === 'sum' || info.agg === 'count') {
          const refs = subtotalRowNums.map((rn) => `${letC}${rn}`).join(',');
          return makeFormulaCell(`${letC}${r}`, `SUM(${refs})`, info.value, styles.getSummaryCellStyle(col, true));
        }
        const lbl = info.agg === 'label' ? 'GRAND TOTAL' : info.formatted;
        return makeStringCell(`${letC}${r}`, lbl, styles.getSummaryCellStyle(col, false), sst);
      });
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells.join('')}</row>`);
      r += 1;
    }

    r = appendSignatures(rowsXml, merges, r);
    const colWidths = maxCharLens.map((len, i) => Math.max(visibleCols[i].kind === 'slNo' ? 8 : 12, Math.min(50, len + 2)));

    const xml = buildWorksheetXml({
      rowsXml,
      colWidths,
      merges,
      freezeRow: headerRowNum,
      autoFilterRef: '',
      orientation,
      paperSize: pageSizeObj.excelPaperSize,
      rowCount: r,
      colCount
    });
    sheetEntries.push({ name, xml, printTitleRow: headerRowNum });
  };

  if (mode === 'active_group' && activeGroupKey && processedData.groups[activeGroupKey]) {
    buildStandardSheet(activeGroupKey === 'All Records' ? 'Report_Data' : activeGroupKey, activeGroupKey, processedData.groups[activeGroupKey]);
  } else if (isGrouped && mode === 'separate_sheets') {
    if (config.includeSummarySheet !== false) {
      buildSummaryIndexSheet();
    }
    processedData.groupKeys.forEach((gKey) => {
      buildStandardSheet(gKey, gKey, processedData.groups[gKey]);
    });
  } else if (isGrouped && mode === 'single_sheet') {
    buildSingleStackedSheet();
  } else {
    buildStandardSheet('Report_Data', 'All Records', processedData.flatRows || []);
  }

  // Assemble OOXML package
  const zip = new JSZip();
  const sheetCount = sheetEntries.length;

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    sheetEntries.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    '</Types>'
  );

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>'
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheetEntries.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId${sheetCount + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    '</Relationships>'
  );

  const definedNames = sheetEntries
    .map((entry, idx) => {
      const escapedSheet = entry.name.replace(/'/g, "''");
      return `<definedName name="_xlnm.Print_Titles" localSheetId="${idx}">'${escapeXml(escapedSheet)}'!$${entry.printTitleRow}:$${entry.printTitleRow}</definedName>`;
    })
    .join('');

  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets>' +
    sheetEntries.map((entry, i) => `<sheet name="${escapeXml(entry.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
    '</sheets>' +
    `<definedNames>${definedNames}</definedNames>` +
    '</workbook>'
  );

  zip.file('xl/styles.xml', styles.buildXml());
  zip.file('xl/sharedStrings.xml', sst.buildXml());
  sheetEntries.forEach((entry, i) => {
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, entry.xml);
  });

  return zip.generateAsync({ type: outputType, compression: 'DEFLATE' });
};

export const exportStudioXlsx = async (processedData, config, options = {}) => {
  const blob = await buildStudioXlsxBytes(processedData, config, { ...options, outputType: 'blob' });
  const safeBase = safeFileName(options.templateName || 'Report');
  triggerBlobDownload(blob, `${safeBase}_Report.xlsx`);
};

// ---------------------------------------------------------------------------
// 3. CSV & BATCH ZIP EXPORTERS
// ---------------------------------------------------------------------------

export const exportStudioCsv = (rows = [], visibleCols = [], templateName = 'Report') => {
  const headerRow = visibleCols.map((c) => `"${String(neutralizeFormulaCell(c.label)).replace(/"/g, '""')}"`).join(',');
  const dataRows = rows.map((row, rIdx) =>
    visibleCols.map((col) => {
      const res = resolveCellValue(row, col, rIdx);
      const out = col.format === 'text' || isLongNumericId(res.raw) ? res.raw : (res.formatted ?? res.raw ?? '');
      return `"${String(neutralizeFormulaCell(out)).replace(/"/g, '""')}"`;
    }).join(',')
  );
  const csvContent = '\uFEFF' + [headerRow, ...dataRows].join('\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  triggerBlobDownload(blob, `${safeFileName(templateName)}.csv`);
};

export const exportStudioZip = async (processedData, config, options = {}) => {
  const { format = 'pdf', templateName = 'Report', sheetName = '' } = options;
  const zip = new JSZip();
  const keys = processedData.groupKeys || ['All Records'];

  for (const gKey of keys) {
    const safeGroup = safeFileName(gKey).slice(0, 50) || 'Group';
    if (format === 'pdf' || format === 'both') {
      const doc = buildStudioPdfDoc(processedData, config, {
        scope: 'active',
        activeGroupKey: gKey,
        templateName,
        sheetName
      });
      addToZip(zip, `PDF_Reports/${safeGroup}_Report.pdf`, doc.output('blob'));
    }
    if (format === 'xlsx' || format === 'both') {
      const xlsxBytes = await buildStudioXlsxBytes(processedData, config, {
        mode: 'active_group',
        activeGroupKey: gKey,
        templateName,
        sheetName,
        outputType: 'uint8array'
      });
      addToZip(zip, `Excel_Reports/${safeGroup}_Report.xlsx`, xlsxBytes);
    }
  }

  const zipBlob = await zip.generateAsync({ type: 'blob' });
  const suffix = format === 'xlsx' ? 'Excel_Batch' : format === 'both' ? 'PDF_and_Excel_Batch' : 'PDF_Batch';
  triggerBlobDownload(zipBlob, `${safeFileName(templateName)}_${suffix}.zip`);
};
