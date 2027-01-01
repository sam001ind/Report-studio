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
  isLongNumericId,
  parseRichTextBlocks
} from './reportStudioEngine.js';

const blendHexWithWhite = (hex, opacity = 0.12) => {
  const [r, g, b] = hexToRgb(hex, [100, 116, 139]);
  const a = Math.max(0.03, Math.min(0.45, Number(opacity) || 0.12));
  return [
    Math.round(255 + (r - 255) * a),
    Math.round(255 + (g - 255) * a),
    Math.round(255 + (b - 255) * a)
  ];
};

const parseDataUrlImage = (dataUrl) => {
  if (!dataUrl || typeof dataUrl !== 'string') return null;
  const m = dataUrl.match(/^data:image\/(png|jpe?g);base64,([A-Za-z0-9+/=\s]+)$/i);
  if (!m) return null;
  const rawExt = m[1].toLowerCase();
  const ext = rawExt === 'jpg' ? 'jpeg' : rawExt;
  const contentType = ext === 'png' ? 'image/png' : 'image/jpeg';
  const cleanB64 = m[2].replace(/\s+/g, '');
  let bytes;
  if (typeof globalThis.Buffer !== 'undefined') {
    bytes = new Uint8Array(globalThis.Buffer.from(cleanB64, 'base64'));
  } else {
    const bin = atob(cleanB64);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  }
  return { ext, contentType, bytes };
};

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
  const printableW = pageWidth - marginMm * 2;
  const headerStyle = config.headerStyle || (config.showHeaderDivider === false ? 'none' : 'accent_line');
  const logo = config.logo || {};
  const secondaryLogo = config.secondaryLogo || {};
  const hasPrimary = Boolean(logo.show && logo.src);
  const hasSecondary = Boolean(secondaryLogo.show && secondaryLogo.src);
  const pW = Math.max(8, Math.min(40, Number(logo.width) || 16));
  const sW = Math.max(8, Math.min(40, Number(secondaryLogo.width) || 16));
  const topPad = headerStyle === 'banner_box' ? 4 : 0;

  let textLeft = marginMm + (headerStyle === 'banner_box' ? 3 : 0);
  let textRight = pageWidth - marginMm - (headerStyle === 'banner_box' ? 3 : 0);
  let logoBottomY = marginMm;

  const isPrimaryCenter = hasPrimary && (logo.position === 'center' || logo.position === 'top') && !hasSecondary;
  const isPrimaryLeft = hasPrimary && !isPrimaryCenter && (logo.position === 'left' || hasSecondary);
  const isPrimaryRight = hasPrimary && !isPrimaryCenter && !isPrimaryLeft && logo.position === 'right';

  // Compute banner height in advance if banner_box
  const headerStartY = marginMm + topPad;
  const linesCfg = Array.isArray(config.headersList) ? config.headersList : [];

  if (isPrimaryLeft) textLeft = marginMm + pW + (headerStyle === 'banner_box' ? 7 : 4);
  if (isPrimaryRight) textRight = pageWidth - marginMm - pW - (headerStyle === 'banner_box' ? 7 : 4);
  if (hasSecondary) textRight = Math.min(textRight, pageWidth - marginMm - sW - (headerStyle === 'banner_box' ? 7 : 4));

  const maxTextW = Math.max(36, textRight - textLeft);

  const preMeasured = [];
  let estTextHeight = 0;
  for (const h of linesCfg) {
    const resolved = resolveTokens(h.text || '', ctx).trim();
    if (!resolved) continue;
    const style = h.bold ? (h.italic ? 'bolditalic' : 'bold') : (h.italic ? 'italic' : 'normal');
    doc.setFont(h.font || 'helvetica', style);
    const size = Math.max(7, Math.min(28, Number(h.size) || 11));
    doc.setFontSize(size);
    const wrapped = doc.splitTextToSize(resolved, isPrimaryCenter ? printableW - 6 : maxTextW);
    preMeasured.push({ h, style, size, wrapped });
    estTextHeight += wrapped.length * (size * 0.44) + 1.5;
  }

  const maxLogoH = Math.max(hasPrimary ? pW : 0, hasSecondary ? sW : 0);
  const boxH = Math.max(isPrimaryCenter ? maxLogoH + 5 + estTextHeight : Math.max(maxLogoH, estTextHeight)) + topPad * 2;

  if (headerStyle === 'banner_box') {
    const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');
    doc.setFillColor(241, 245, 249);
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.25);
    doc.roundedRect(marginMm, marginMm, printableW, boxH, 1.8, 1.8, 'FD');
    doc.setFillColor(ar, ag, ab);
    doc.rect(marginMm, marginMm, printableW, 1.4, 'F');
  }

  if (hasPrimary) {
    try {
      let lx = (pageWidth - pW) / 2;
      if (isPrimaryLeft) lx = marginMm + (headerStyle === 'banner_box' ? 3 : 0);
      else if (isPrimaryRight) lx = pageWidth - marginMm - pW - (headerStyle === 'banner_box' ? 3 : 0);
      const imgFormat = /image\/jpe?g/i.test(String(logo.src)) ? 'JPEG' : 'PNG';
      doc.addImage(logo.src, imgFormat, lx, headerStartY, pW, pW);
      logoBottomY = Math.max(logoBottomY, headerStartY + pW);
    } catch {
      // Ignore corrupt logo
    }
  }

  if (hasSecondary) {
    try {
      const sx = pageWidth - marginMm - sW - (headerStyle === 'banner_box' ? 3 : 0);
      const imgFormat = /image\/jpe?g/i.test(String(secondaryLogo.src)) ? 'JPEG' : 'PNG';
      doc.addImage(secondaryLogo.src, imgFormat, sx, headerStartY, sW, sW);
      logoBottomY = Math.max(logoBottomY, headerStartY + sW);
    } catch {
      // Ignore corrupt secondary logo
    }
  }

  let textY = isPrimaryCenter ? logoBottomY + 3.5 : headerStartY + 2;
  const hasSideLogo = isPrimaryLeft || isPrimaryRight || hasSecondary;

  for (const item of preMeasured) {
    const { h, style, size, wrapped } = item;
    doc.setFont(h.font || 'helvetica', style);
    doc.setFontSize(size);
    const [r, g, b] = hexToRgb(h.color || '#0f172a');
    doc.setTextColor(r, g, b);
    const align = h.align || 'center';
    let x = hasSideLogo ? (textLeft + textRight) / 2 : pageWidth / 2;
    if (align === 'left') x = hasSideLogo ? textLeft : (marginMm + (headerStyle === 'banner_box' ? 3 : 0));
    else if (align === 'right') x = hasSideLogo ? textRight : (pageWidth - marginMm - (headerStyle === 'banner_box' ? 3 : 0));
    doc.text(wrapped, x, textY + size * 0.35, { align });
    textY += wrapped.length * (size * 0.44) + 1.5;
  }

  let bottomY = headerStyle === 'banner_box'
    ? marginMm + boxH + 3
    : Math.max(logoBottomY, textY);

  if (headerStyle === 'accent_line') {
    const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');
    doc.setDrawColor(ar, ag, ab);
    doc.setLineWidth(0.55);
    doc.line(marginMm, bottomY + 1.5, pageWidth - marginMm, bottomY + 1.5);
    bottomY += 4.5;
  } else if (headerStyle === 'double_rule') {
    const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');
    doc.setDrawColor(ar, ag, ab);
    doc.setLineWidth(0.65);
    doc.line(marginMm, bottomY + 1.2, pageWidth - marginMm, bottomY + 1.2);
    doc.setLineWidth(0.2);
    doc.line(marginMm, bottomY + 2.6, pageWidth - marginMm, bottomY + 2.6);
    bottomY += 5.5;
  } else if (headerStyle === 'none') {
    bottomY += 2.5;
  }
  return bottomY;
};

const drawPdfMetaStrip = (doc, config, ctx, startY, marginMm) => {
  const items = (config.metaFields?.items || []).filter((it) => it && (it.label || it.value));
  if (!config.metaFields?.show || items.length === 0) return startY;

  const pageWidth = doc.internal.pageSize.getWidth();
  const printableW = pageWidth - marginMm * 2;
  const cols = items.length === 1 ? 1 : 2;
  const colW = printableW / cols;
  const rowH = 6.2;
  const rows = Math.ceil(items.length / cols);
  const totalH = rows * rowH + 2;

  doc.setFillColor(248, 250, 252);
  doc.setDrawColor(203, 213, 225);
  doc.setLineWidth(0.2);
  doc.rect(marginMm, startY, printableW, totalH, 'FD');

  items.forEach((it, idx) => {
    const r = Math.floor(idx / cols);
    const c = idx % cols;
    const x = marginMm + c * colW + 2.5;
    const y = startY + r * rowH + 4.8;
    const lbl = String(it.label || '').trim();
    const val = resolveTokens(it.value || '', ctx);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    const lblText = lbl ? `${lbl}: ` : '';
    doc.text(lblText, x, y);
    const lw = doc.getTextWidth(lblText);
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(15, 23, 42);
    doc.text(val, x + lw, y, { maxWidth: Math.max(10, colW - lw - 5) });
  });

  return startY + totalH + 3.5;
};

const drawPdfNarrative = (doc, title, text, boxed, config, ctx, startY, marginMm) => {
  const resolvedText = resolveTokens(text || '', ctx).trim();
  const blocks = parseRichTextBlocks(resolvedText);
  if (!title && blocks.length === 0) return startY;

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const printableW = pageWidth - marginMm * 2;
  const pad = boxed ? 3.5 : 0.5;
  const innerW = printableW - pad * 2;

  let h = pad * 2;
  if (title) h += 5;
  const laidOut = blocks.map((blk) => {
    const isH = blk.type === 'heading';
    const isB = blk.type === 'bullet';
    doc.setFont('helvetica', isH || blk.runs.every((r) => r.bold) ? 'bold' : 'normal');
    doc.setFontSize(isH ? 9.5 : 8.5);
    const prefix = isB ? '•  ' : '';
    const wrapped = doc.splitTextToSize(`${prefix}${blk.plainText}`, innerW - (isB ? 2 : 0));
    h += wrapped.length * (isH ? 4.4 : 3.9) + (isH ? 1.2 : 0.8);
    return { blk, wrapped, isH, isB };
  });

  let y = startY;
  if (y + h > pageHeight - 16) {
    doc.addPage();
    y = marginMm + 4;
  }

  if (boxed) {
    const [ar, ag, ab] = hexToRgb(config.tableTheme?.accentColor || '#0284c7');
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.2);
    doc.roundedRect(marginMm, y, printableW, h, 1.2, 1.2, 'FD');
    doc.setFillColor(ar, ag, ab);
    doc.rect(marginMm, y, 1.1, h, 'F');
  }

  let cy = y + pad + 3;
  if (title) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(15, 23, 42);
    doc.text(resolveTokens(title, ctx), marginMm + pad + 1, cy);
    cy += 4.8;
  }

  laidOut.forEach(({ blk, wrapped, isH, isB }) => {
    doc.setFont('helvetica', isH || blk.runs.every((r) => r.bold) ? 'bold' : (blk.runs.every((r) => r.italic) ? 'italic' : 'normal'));
    doc.setFontSize(isH ? 9.2 : 8.3);
    doc.setTextColor(isH ? 15 : 51, isH ? 23 : 65, isH ? 42 : 85);
    doc.text(wrapped, marginMm + pad + (isB ? 2.5 : 1), cy);
    cy += wrapped.length * (isH ? 4.4 : 3.9) + (isH ? 1.2 : 0.8);
  });

  return y + h + 3.5;
};

const drawPdfWatermark = (doc, config, pageWidth, pageHeight) => {
  const wm = config.watermark || {};
  if (!wm.show || !String(wm.text || '').trim()) return;
  const [r, g, b] = blendHexWithWhite(wm.color || '#64748b', wm.opacity ?? 0.12);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(Math.min(62, Math.max(32, Math.round(pageWidth * 0.22))));
  doc.setTextColor(r, g, b);
  doc.text(String(wm.text).trim().toUpperCase(), pageWidth / 2, pageHeight / 2, {
    align: 'center',
    angle: 42
  });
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

    if (gIdx === 0 || startFreshPage) {
      cursorY = drawPdfMetaStrip(doc, config, tokenCtx, cursorY, marginMm);
    }

    if (config.narrative?.showIntro && (gIdx === 0 || startFreshPage)) {
      cursorY = drawPdfNarrative(
        doc,
        config.narrative.introTitle,
        config.narrative.introText,
        Boolean(config.narrative.introBoxed),
        config,
        tokenCtx,
        cursorY,
        marginMm
      );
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

    if (config.narrative?.showOutro && (startFreshPage || gIdx === targetKeys.length - 1)) {
      cursorY = drawPdfNarrative(
        doc,
        config.narrative.outroTitle,
        config.narrative.outroText,
        Boolean(config.narrative.outroBoxed),
        config,
        tokenCtx,
        cursorY,
        marginMm
      );
    }

    if (startFreshPage || gIdx === targetKeys.length - 1) {
      cursorY = drawPdfSignatures(doc, config, cursorY, marginMm);
    }
  });

  // Two-pass repeating watermark & footer on every page
  const totalPages = doc.internal.getNumberOfPages();
  if (config.watermark?.show && String(config.watermark?.text || '').trim()) {
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      drawPdfWatermark(doc, config, pageWidth, pageHeight);
    }
  }

  if (config.footer?.show !== false) {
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

  const metaStyle = addXf({
    fontId: addFont({ size: 9, bold: false, color: '#334155' }),
    fillId: addFill('#f8fafc'),
    borderId: addBorder({ style: 'grid', color: '#cbd5e1' }),
    align: 'left',
    wrap: true
  });

  const narrativeTitleStyle = addXf({
    fontId: addFont({ size: 10, bold: true, color: '#0f172a' }),
    fillId: addFill('#f1f5f9'),
    borderId: addBorder({ style: 'horizontal', color: config.tableTheme?.accentColor || '#0284c7', topStyle: 'thin' }),
    align: 'left',
    wrap: true
  });

  const narrativeBodyStyle = addXf({
    fontId: addFont({ size: 9, bold: false, color: '#334155' }),
    fillId: addFill('#f8fafc'),
    borderId: addBorder({ style: 'horizontal', color: '#cbd5e1', bottomStyle: 'thin' }),
    align: 'left',
    wrap: true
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
    metaStyle,
    narrativeTitleStyle,
    narrativeBodyStyle,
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

const buildDrawingXml = (anchors) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  anchors.map((anc, idx) => (
    '<xdr:twoCellAnchor editAs="oneCell">' +
    `<xdr:from><xdr:col>${anc.fromCol}</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>${anc.fromRow}</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>${anc.toCol}</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>${anc.toRow}</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:to>` +
    '<xdr:pic>' +
    '<xdr:nvPicPr>' +
    `<xdr:cNvPr id="${idx + 2}" name="${escapeXml(anc.name)}"/>` +
    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>' +
    '</xdr:nvPicPr>' +
    '<xdr:blipFill>' +
    `<a:blip r:embed="${anc.rId}"/>` +
    '<a:stretch><a:fillRect/></a:stretch>' +
    '</xdr:blipFill>' +
    '<xdr:spPr>' +
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="600000" cy="600000"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    '</xdr:spPr>' +
    '</xdr:pic>' +
    '<xdr:clientData/>' +
    '</xdr:twoCellAnchor>'
  )).join('') +
  '</xdr:wsDr>';

const buildDrawingRelsXml = (anchors) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  anchors.map((anc) =>
    `<Relationship Id="${anc.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${anc.mediaFile}"/>`
  ).join('') +
  '</Relationships>';

const buildWorksheetRelsXml = (drawingIndex) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingIndex}.xml"/>` +
  '</Relationships>';

const buildWorksheetXml = ({
  rowsXml,
  colWidths,
  merges,
  freezeRow,
  autoFilterRef,
  orientation,
  paperSize,
  rowCount,
  colCount,
  hasDrawing = false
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
  const drawingXml = hasDrawing ? '<drawing r:id="rId1"/>' : '';
  const nsR = hasDrawing ? ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' : '';

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"${nsR}>` +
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
    drawingXml +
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
  const sheetEntries = []; // { name, xml, printTitleRow, hasDrawing }

  // Prepare optional embedded logos for OOXML media folder
  const mediaFiles = []; // { fileName, ext, contentType, bytes }
  const logoAnchorsTemplate = [];
  const primaryImg = config.logo?.show ? parseDataUrlImage(config.logo?.src) : null;
  const secondaryImg = config.secondaryLogo?.show ? parseDataUrlImage(config.secondaryLogo?.src) : null;

  if (primaryImg) {
    const fileName = `image${mediaFiles.length + 1}.${primaryImg.ext}`;
    mediaFiles.push({ fileName, ...primaryImg });
    const pos = config.logo?.position || 'left';
    const fromCol = pos === 'center' && !secondaryImg
      ? Math.max(0, Math.floor(colCount / 2) - 1)
      : (pos === 'right' && !secondaryImg ? Math.max(0, colCount - 1) : 0);
    logoAnchorsTemplate.push({
      rId: `rId${logoAnchorsTemplate.length + 1}`,
      mediaFile: fileName,
      name: 'Primary_Logo',
      fromCol,
      toCol: Math.min(colCount, fromCol + 1),
      fromRow: 0,
      toRow: 3
    });
  }
  if (secondaryImg) {
    const fileName = `image${mediaFiles.length + 1}.${secondaryImg.ext}`;
    mediaFiles.push({ fileName, ...secondaryImg });
    const fromCol = Math.max(0, colCount - 1);
    logoAnchorsTemplate.push({
      rId: `rId${logoAnchorsTemplate.length + 1}`,
      mediaFile: fileName,
      name: 'Secondary_Logo',
      fromCol,
      toCol: colCount,
      fromRow: 0,
      toRow: 3
    });
  }
  const hasLogos = logoAnchorsTemplate.length > 0;

  const appendNarrativeRows = (rowsXml, merges, startRow, title, text, tokenCtx) => {
    const blocks = parseRichTextBlocks(resolveTokens(text || '', tokenCtx));
    if (!title && blocks.length === 0) return startRow;
    let r = startRow;
    if (title) {
      rowsXml.push(`<row r="${r}" ht="19" customHeight="1">${makeStringCell(`A${r}`, resolveTokens(title, tokenCtx), styles.narrativeTitleStyle, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    }
    blocks.forEach((blk) => {
      const lineText = blk.type === 'bullet' ? `• ${blk.plainText}` : blk.plainText;
      const ht = Math.max(17, Math.ceil(lineText.length / Math.max(60, colCount * 14)) * 15);
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${makeStringCell(`A${r}`, lineText, styles.narrativeBodyStyle, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    });
    rowsXml.push(`<row r="${r}" ht="7" customHeight="1"/>`);
    return r + 1;
  };

  const appendHeaderAndKpi = (rowsXml, merges, tokenCtx, targetRows) => {
    let r = 1;
    (config.headersList || []).forEach((h) => {
      const text = resolveTokens(h.text || '', tokenCtx).trim();
      if (!text) return;
      const st = styles.getHeaderLineStyle(h);
      const ht = Math.max(19, Math.round((Number(h.size) || 11) * 1.75));
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${makeStringCell(`A${r}`, text, st, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    });

    // Ensure enough vertical room for embedded top logo(s)
    if (hasLogos) {
      while (r <= 3) {
        rowsXml.push(`<row r="${r}" ht="18" customHeight="1"/>`);
        r += 1;
      }
    }

    // Metadata Info Strip
    const metaItems = (config.metaFields?.items || []).filter((it) => it && (it.label || it.value));
    if (config.metaFields?.show && metaItems.length > 0) {
      const pairs = metaItems.map((it) => `${it.label ? `${it.label}: ` : ''}${resolveTokens(it.value || '', tokenCtx)}`);
      const half = Math.max(1, Math.floor(colCount / 2));
      for (let i = 0; i < pairs.length; i += 2) {
        const leftText = pairs[i];
        const rightText = pairs[i + 1] || '';
        const cells = [makeStringCell(`A${r}`, leftText, styles.metaStyle, sst)];
        if (rightText && colCount > 1) {
          if (half > 1) merges.push(`A${r}:${colIndexToLetter(half - 1)}${r}`);
          const rStartLet = colIndexToLetter(half);
          cells.push(makeStringCell(`${rStartLet}${r}`, rightText, styles.metaStyle, sst));
          if (colCount - 1 > half) merges.push(`${rStartLet}${r}:${lastColLetter}${r}`);
        } else if (colCount > 1) {
          merges.push(`A${r}:${lastColLetter}${r}`);
        }
        rowsXml.push(`<row r="${r}" ht="18" customHeight="1">${cells.join('')}</row>`);
        r += 1;
      }
    }

    // Intro Narrative
    if (config.narrative?.showIntro) {
      r = appendNarrativeRows(rowsXml, merges, r, config.narrative.introTitle, config.narrative.introText, tokenCtx);
    }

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

    if (config.narrative?.showOutro) {
      r = appendNarrativeRows(rowsXml, merges, r + 1, config.narrative.outroTitle, config.narrative.outroText, tokenCtx);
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
      colCount,
      hasDrawing: hasLogos
    });
    sheetEntries.push({ name, xml, printTitleRow: headerRowNum, hasDrawing: hasLogos });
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

    if (config.narrative?.showOutro) {
      r = appendNarrativeRows(rowsXml, merges, r + 1, config.narrative.outroTitle, config.narrative.outroText, tokenCtx);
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
      colCount,
      hasDrawing: hasLogos
    });
    sheetEntries.push({ name, xml, printTitleRow: headerRowNum, hasDrawing: hasLogos });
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
  const mediaExtDefaults = [];
  const seenExts = new Set();
  mediaFiles.forEach((mf) => {
    if (!seenExts.has(mf.ext)) {
      seenExts.add(mf.ext);
      mediaExtDefaults.push(`<Default Extension="${mf.ext}" ContentType="${mf.contentType}"/>`);
    }
  });
  const drawingOverrides = [];
  sheetEntries.forEach((entry, i) => {
    if (entry.hasDrawing) {
      drawingOverrides.push(`<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    }
  });

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    mediaExtDefaults.join('') +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    sheetEntries.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    drawingOverrides.join('') +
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
  mediaFiles.forEach((mf) => {
    zip.file(`xl/media/${mf.fileName}`, mf.bytes);
  });
  sheetEntries.forEach((entry, i) => {
    const sNum = i + 1;
    zip.file(`xl/worksheets/sheet${sNum}.xml`, entry.xml);
    if (entry.hasDrawing) {
      zip.file(`xl/worksheets/_rels/sheet${sNum}.xml.rels`, buildWorksheetRelsXml(sNum));
      zip.file(`xl/drawings/drawing${sNum}.xml`, buildDrawingXml(logoAnchorsTemplate));
      zip.file(`xl/drawings/_rels/drawing${sNum}.xml.rels`, buildDrawingRelsXml(logoAnchorsTemplate));
    }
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

// ---------------------------------------------------------------------------
// 4. MULTI-SECTION REPORT PACK EXPORTERS (ONE XLSX / ONE PDF)
// ---------------------------------------------------------------------------

/**
 * Generates ONE styled OOXML `.xlsx` containing an optional Overview_Index tab
 * plus a styled worksheet tab for every section in `sectionResults`.
 */
export const buildReportPackXlsxBytes = async (sectionResults = [], rootConfig = {}, options = {}) => {
  const {
    templateName = 'Report_Pack',
    includeOverviewSheet = true,
    outputType = 'uint8array'
  } = options;

  const validSections = (Array.isArray(sectionResults) ? sectionResults : []).filter((sr) => sr && sr.processedData);
  const styles = createOoxmlStyleRegistry(rootConfig);
  const sst = createSharedStrings();
  const pageSizeObj = PAGE_SIZES_MM[rootConfig.pageSize] || PAGE_SIZES_MM.A4;
  const orientation = rootConfig.orientation === 'landscape' ? 'landscape' : 'portrait';
  const density = DENSITY_OPTIONS[rootConfig.tableTheme?.density] || DENSITY_OPTIONS.normal;
  const nowDate = new Date().toLocaleDateString('en-GB');
  const nowTime = new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });

  const mediaFiles = [];
  const logoAnchorsTemplate = [];
  const primaryImg = rootConfig.logo?.show ? parseDataUrlImage(rootConfig.logo?.src) : null;
  const secondaryImg = rootConfig.secondaryLogo?.show ? parseDataUrlImage(rootConfig.secondaryLogo?.src) : null;
  const maxColSpan = Math.max(4, ...validSections.map((sr) => getVisibleColumns(sr.effectiveConfig).length));

  if (primaryImg) {
    const fileName = `image${mediaFiles.length + 1}.${primaryImg.ext}`;
    mediaFiles.push({ fileName, ...primaryImg });
    logoAnchorsTemplate.push({
      rId: `rId${logoAnchorsTemplate.length + 1}`,
      mediaFile: fileName,
      name: 'Primary_Logo',
      fromCol: 0,
      toCol: 1,
      fromRow: 0,
      toRow: 3
    });
  }
  if (secondaryImg) {
    const fileName = `image${mediaFiles.length + 1}.${secondaryImg.ext}`;
    mediaFiles.push({ fileName, ...secondaryImg });
    logoAnchorsTemplate.push({
      rId: `rId${logoAnchorsTemplate.length + 1}`,
      mediaFile: fileName,
      name: 'Secondary_Logo',
      fromCol: Math.max(1, maxColSpan - 1),
      toCol: maxColSpan,
      fromRow: 0,
      toRow: 3
    });
  }
  const hasLogos = logoAnchorsTemplate.length > 0;

  const usedSheetNames = new Set();
  const sheetEntries = [];

  if (includeOverviewSheet && validSections.length > 1) {
    const name = sanitizeExcelSheetName('Overview_Index', usedSheetNames);
    const rowsXml = [];
    const merges = [];
    rowsXml.push(`<row r="1" ht="26" customHeight="1">${makeStringCell('A1', `${templateName} — Report Pack Overview`, styles.getHeaderLineStyle({ size: 14, bold: true, color: '#0f172a', align: 'center' }), sst)}</row>`);
    merges.push('A1:D1');
    rowsXml.push(`<row r="2" ht="18" customHeight="1">${makeStringCell('A2', `${validSections.length} Report Sections • Generated on ${nowDate} ${nowTime}`, styles.getHeaderLineStyle({ size: 9.5, color: '#475569', align: 'center' }), sst)}</row>`);
    merges.push('A2:D2');
    rowsXml.push('<row r="3" ht="8" customHeight="1"/>');
    rowsXml.push(
      '<row r="4" ht="24" customHeight="1">' +
      ['#', 'Section Name', 'Description', 'Rows Exported']
        .map((h, i) => makeStringCell(`${colIndexToLetter(i)}4`, h, styles.tableHeaderStyle, sst))
        .join('') +
      '</row>'
    );

    let r = 5;
    validSections.forEach((sr, idx) => {
      const zebra = idx % 2 === 1;
      rowsXml.push(
        `<row r="${r}" ht="20" customHeight="1">` +
        makeNumberCell(`A${r}`, idx + 1, styles.getBodyCellStyle({ col: { format: 'integer', align: 'center', bold: true }, zebra })) +
        makeStringCell(`B${r}`, sr.section.name || `Section ${idx + 1}`, styles.getBodyCellStyle({ col: { format: 'text', align: 'left', bold: true }, zebra }), sst) +
        makeStringCell(`C${r}`, sr.section.subtitle || '', styles.getBodyCellStyle({ col: { format: 'text', align: 'left' }, zebra }), sst) +
        makeNumberCell(`D${r}`, sr.processedData.flatRows.length, styles.getBodyCellStyle({ col: { format: 'integer', align: 'right' }, zebra })) +
        '</row>'
      );
      r += 1;
    });

    const xml = buildWorksheetXml({
      rowsXml,
      colWidths: [8, 34, 52, 16],
      merges,
      freezeRow: 4,
      autoFilterRef: `A4:D${Math.max(4, r - 1)}`,
      orientation,
      paperSize: pageSizeObj.excelPaperSize,
      rowCount: r,
      colCount: 4,
      hasDrawing: false
    });
    sheetEntries.push({ name, xml, printTitleRow: 4, hasDrawing: false, anchors: [] });
  }

  validSections.forEach((sr, sIdx) => {
    const cfg = sr.effectiveConfig;
    const pData = sr.processedData;
    const visibleCols = getVisibleColumns(cfg);
    const colCount = Math.max(1, visibleCols.length);
    const lastColLetter = colIndexToLetter(colCount - 1);
    const sheetName = sanitizeExcelSheetName(sr.section.sheetName || sr.section.name || `Section_${sIdx + 1}`, usedSheetNames);
    const rowsXml = [];
    const merges = [];
    const rows = pData.flatRows || [];
    const tokenCtx = {
      group: sr.section.name || `Section ${sIdx + 1}`,
      count: rows.length,
      totalRows: pData.totalSourceRows,
      date: nowDate,
      time: nowTime,
      sheet: sheetName,
      title: templateName
    };

    let r = 1;
    (cfg.headersList || []).forEach((h) => {
      const text = resolveTokens(h.text || '', tokenCtx).trim();
      if (!text) return;
      const st = styles.getHeaderLineStyle(h);
      const ht = Math.max(19, Math.round((Number(h.size) || 11) * 1.75));
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${makeStringCell(`A${r}`, text, st, sst)}</row>`);
      if (colCount > 1) merges.push(`A${r}:${lastColLetter}${r}`);
      r += 1;
    });

    if (hasLogos) {
      while (r <= 3) {
        rowsXml.push(`<row r="${r}" ht="18" customHeight="1"/>`);
        r += 1;
      }
    }

    if (cfg.kpiCards?.show) {
      const kpis = computeKpiItems(rows, ['All Records'], cfg, visibleCols);
      if (kpis.length > 0 && colCount >= kpis.length) {
        rowsXml.push(`<row r="${r}" ht="7" customHeight="1"/>`);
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

    rowsXml.push(`<row r="${r}" ht="7" customHeight="1"/>`);
    r += 1;

    const headerRowNum = r;
    rowsXml.push(
      `<row r="${r}" ht="25" customHeight="1">` +
      visibleCols.map((col, cIdx) => makeStringCell(`${colIndexToLetter(cIdx)}${r}`, col.label, styles.tableHeaderStyle, sst)).join('') +
      '</row>'
    );
    r += 1;

    const dataStartRow = r;
    const maxCharLens = visibleCols.map((c) => Math.max(10, String(c.label || '').length + 3));

    rows.forEach((row, rIdx) => {
      const zebra = cfg.tableTheme?.zebra !== false && rIdx % 2 === 1;
      const cells = visibleCols.map((col, cIdx) => {
        const res = resolveCellValue(row, col, rIdx);
        const condHit = evaluateConditionalRules(res, col, cfg.conditionalRules);
        const forceText = col.format === 'text' || isLongNumericId(res.raw);
        const st = styles.getBodyCellStyle({ col, zebra, condHit, forceText });
        const ref = `${colIndexToLetter(cIdx)}${r}`;
        const displayLen = String(res.formatted ?? '').length;
        if (displayLen > maxCharLens[cIdx]) maxCharLens[cIdx] = Math.min(48, displayLen + 2);

        if (!forceText && res.isNumber && Number.isFinite(res.numericValue)) {
          return makeNumberCell(ref, res.numericValue, st);
        }
        return makeStringCell(ref, col.format === 'upper' || col.format === 'title' || col.format === 'date_dmy' ? res.formatted : (res.raw ?? ''), st, sst);
      });
      rowsXml.push(`<row r="${r}" ht="${density.excelRowHeight}" customHeight="1">${cells.join('')}</row>`);
      r += 1;
    });

    const dataEndRow = r - 1;
    const summary = computeSummaryRow(rows, visibleCols);
    if (summary.hasSummaryRow && rows.length > 0) {
      const sumCells = visibleCols.map((col, cIdx) => {
        const cellInfo = summary.cells[cIdx];
        const colLetter = colIndexToLetter(cIdx);
        const ref = `${colLetter}${r}`;
        const formula = buildSummaryFormulaForRange(cellInfo.agg, colLetter, dataStartRow, dataEndRow);
        if (formula) {
          return makeFormulaCell(ref, formula, cellInfo.value, styles.getSummaryCellStyle(col, true));
        }
        return makeStringCell(ref, cellInfo.formatted || '', styles.getSummaryCellStyle(col, false), sst);
      });
      rowsXml.push(`<row r="${r}" ht="21" customHeight="1">${sumCells.join('')}</row>`);
      r += 1;
    }

    const colWidths = maxCharLens.map((len, i) => Math.max(visibleCols[i].kind === 'slNo' ? 7 : 11, Math.min(50, len + 2)));
    const autoFilterRef = rows.length > 0 ? `A${headerRowNum}:${lastColLetter}${Math.max(headerRowNum, dataEndRow)}` : '';

    // Per-sheet logo anchor clamped to actual colCount
    const sheetAnchors = logoAnchorsTemplate.map((anc) => ({
      ...anc,
      fromCol: anc.name === 'Secondary_Logo' ? Math.max(0, colCount - 1) : 0,
      toCol: anc.name === 'Secondary_Logo' ? colCount : Math.min(colCount, 1)
    }));

    const xml = buildWorksheetXml({
      rowsXml,
      colWidths,
      merges,
      freezeRow: headerRowNum,
      autoFilterRef,
      orientation,
      paperSize: pageSizeObj.excelPaperSize,
      rowCount: r,
      colCount,
      hasDrawing: hasLogos
    });
    sheetEntries.push({ name: sheetName, xml, printTitleRow: headerRowNum, hasDrawing: hasLogos, anchors: sheetAnchors });
  });

  const zip = new JSZip();
  const sheetCount = sheetEntries.length;
  const mediaExtDefaults = [];
  const seenExts = new Set();
  mediaFiles.forEach((mf) => {
    if (!seenExts.has(mf.ext)) {
      seenExts.add(mf.ext);
      mediaExtDefaults.push(`<Default Extension="${mf.ext}" ContentType="${mf.contentType}"/>`);
    }
  });
  const drawingOverrides = [];
  sheetEntries.forEach((entry, i) => {
    if (entry.hasDrawing) {
      drawingOverrides.push(`<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    }
  });

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    mediaExtDefaults.join('') +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    sheetEntries.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    drawingOverrides.join('') +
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
  mediaFiles.forEach((mf) => {
    zip.file(`xl/media/${mf.fileName}`, mf.bytes);
  });
  sheetEntries.forEach((entry, i) => {
    const sNum = i + 1;
    zip.file(`xl/worksheets/sheet${sNum}.xml`, entry.xml);
    if (entry.hasDrawing) {
      zip.file(`xl/worksheets/_rels/sheet${sNum}.xml.rels`, buildWorksheetRelsXml(sNum));
      zip.file(`xl/drawings/drawing${sNum}.xml`, buildDrawingXml(entry.anchors));
      zip.file(`xl/drawings/_rels/drawing${sNum}.xml.rels`, buildDrawingRelsXml(entry.anchors));
    }
  });

  return zip.generateAsync({ type: outputType, compression: 'DEFLATE' });
};

export const exportReportPackXlsx = async (sectionResults, rootConfig, options = {}) => {
  const blob = await buildReportPackXlsxBytes(sectionResults, rootConfig, { ...options, outputType: 'blob' });
  triggerBlobDownload(blob, `${safeFileName(options.templateName || 'Report_Pack')}_Pack.xlsx`);
};

/**
 * Generates ONE unified vector PDF containing every section in `sectionResults`
 * on fresh pages with letterhead, dual logos, KPIs, auto-fit tables, watermarks & Page X of Y.
 */
export const buildReportPackPdfDoc = (sectionResults = [], rootConfig = {}, options = {}) => {
  const { templateName = 'Report_Pack' } = options;
  const validSections = (Array.isArray(sectionResults) ? sectionResults : []).filter((sr) => sr && sr.processedData);

  const pageSizeKey = PAGE_SIZES_MM[rootConfig.pageSize] ? rootConfig.pageSize : 'A4';
  const orientation = rootConfig.orientation === 'landscape' ? 'landscape' : 'portrait';
  const marginMm = MARGIN_PRESETS_MM[rootConfig.margins] ?? MARGIN_PRESETS_MM.normal;
  const density = DENSITY_OPTIONS[rootConfig.tableTheme?.density] || DENSITY_OPTIONS.normal;
  const borderStyle = rootConfig.tableTheme?.borderStyle || 'grid';
  const doc = createReportPdf(orientation === 'landscape' ? 'l' : 'p', 'mm', pageSizeKey.toLowerCase());
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const printableW = pageWidth - marginMm * 2;
  const footerReserve = rootConfig.footer?.show !== false ? 12 : 4;
  const nowDate = new Date().toLocaleDateString('en-GB');
  const nowTime = new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });

  const [hBgR, hBgG, hBgB] = hexToRgb(rootConfig.tableTheme?.headerBg, [15, 23, 42]);
  const [hTxtR, hTxtG, hTxtB] = hexToRgb(rootConfig.tableTheme?.headerColor, [255, 255, 255]);
  const [bdrR, bdrG, bdrB] = hexToRgb(rootConfig.tableTheme?.borderColor, [203, 213, 225]);
  const [zBgR, zBgG, zBgB] = hexToRgb(rootConfig.tableTheme?.zebraBg, [248, 250, 252]);

  validSections.forEach((sr, sIdx) => {
    const cfg = sr.effectiveConfig;
    const pData = sr.processedData;
    const rows = pData.flatRows || [];
    const visibleCols = getVisibleColumns(cfg);
    if (sIdx > 0) doc.addPage();

    const tokenCtx = {
      group: sr.section.name || `Section ${sIdx + 1}`,
      count: rows.length,
      totalRows: pData.totalSourceRows,
      date: nowDate,
      time: nowTime,
      sheet: sr.section.sheetName || '',
      title: templateName
    };

    let cursorY = drawPdfHeader(doc, cfg, tokenCtx, marginMm);
    if (sIdx === 0) cursorY = drawPdfMetaStrip(doc, cfg, tokenCtx, cursorY, marginMm);
    if (sIdx === 0 && cfg.narrative?.showIntro) {
      cursorY = drawPdfNarrative(doc, cfg.narrative.introTitle, cfg.narrative.introText, Boolean(cfg.narrative.introBoxed), cfg, tokenCtx, cursorY, marginMm);
    }
    if (cfg.kpiCards?.show) {
      const kpis = computeKpiItems(rows, ['All Records'], cfg, visibleCols);
      cursorY = drawPdfKpiStrip(doc, kpis, cfg, cursorY, marginMm);
    }

    const colWidths = computePdfColumnWidths(visibleCols, printableW, cfg.autoFitColumns !== false);
    const columnStyles = {};
    visibleCols.forEach((col, i) => {
      columnStyles[i] = { cellWidth: colWidths[i], halign: col.align || 'left', valign: 'middle', fontStyle: col.bold ? 'bold' : 'normal' };
    });

    const bodyFontSize = Math.max(5.5, Math.min(12, visibleCols.length > 14 ? 6.2 : visibleCols.length > 10 ? 7 : Number(cfg.tableTheme?.fontSize) || 8.2));
    const headFontSize = Math.max(5.8, Math.min(12, bodyFontSize + 0.25));

    const condStylesMap = new Map();
    const body = rows.map((row, rIdx) =>
      visibleCols.map((col, cIdx) => {
        const res = resolveCellValue(row, col, rIdx);
        const hit = evaluateConditionalRules(res, col, cfg.conditionalRules);
        if (hit) condStylesMap.set(`${rIdx}:${cIdx}`, hit);
        return res.formatted;
      })
    );

    const summary = computeSummaryRow(rows, visibleCols);
    const summaryRowIndex = summary.hasSummaryRow ? body.length : -1;
    if (summary.hasSummaryRow) body.push(summary.cells.map((c) => c.formatted));

    autoTable(doc, {
      startY: cursorY,
      margin: { left: marginMm, right: marginMm, top: marginMm, bottom: marginMm + footerReserve },
      head: [visibleCols.map((c) => c.label)],
      body,
      theme: borderStyle === 'grid' ? 'grid' : 'plain',
      showHead: 'everyPage',
      styles: {
        font: 'helvetica',
        fontSize: bodyFontSize,
        valign: 'middle',
        cellPadding: Math.max(1.2, visibleCols.length > 14 ? 1.4 : density.pdfPadding),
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
      alternateRowStyles: cfg.tableTheme?.zebra !== false ? { fillColor: [zBgR, zBgG, zBgB] } : undefined,
      columnStyles,
      didParseCell: (data) => {
        if (data.section !== 'body') return;
        if (data.row.index === summaryRowIndex) {
          data.cell.styles.fillColor = [226, 232, 240];
          data.cell.styles.textColor = [15, 23, 42];
          data.cell.styles.fontStyle = 'bold';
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
    if (sIdx === validSections.length - 1) {
      if (cfg.narrative?.showOutro) {
        cursorY = drawPdfNarrative(doc, cfg.narrative.outroTitle, cfg.narrative.outroText, Boolean(cfg.narrative.outroBoxed), cfg, tokenCtx, cursorY, marginMm);
      }
      drawPdfSignatures(doc, cfg, cursorY, marginMm);
    }
  });

  const totalPages = doc.internal.getNumberOfPages();
  if (rootConfig.watermark?.show && String(rootConfig.watermark?.text || '').trim()) {
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      drawPdfWatermark(doc, rootConfig, pageWidth, pageHeight);
    }
  }
  if (rootConfig.footer?.show !== false) {
    const footY = pageHeight - 7;
    const leftText = resolveTokens(rootConfig.footer?.leftText || '', { group: templateName, count: validSections.length, date: nowDate, time: nowTime, title: templateName }).trim();
    for (let p = 1; p <= totalPages; p++) {
      doc.setPage(p);
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.2);
      doc.line(marginMm, footY - 4, pageWidth - marginMm, footY - 4);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      if (leftText) doc.text(leftText, marginMm, footY);
      if (rootConfig.footer?.showDate !== false) doc.text(`Generated: ${nowDate} ${nowTime}`, pageWidth / 2, footY, { align: 'center' });
      if (rootConfig.footer?.showPageNumbers !== false) doc.text(`Page ${p} of ${totalPages}`, pageWidth - marginMm, footY, { align: 'right' });
    }
  }

  return doc;
};

export const exportReportPackPdf = (sectionResults, rootConfig, options = {}) => {
  const doc = buildReportPackPdfDoc(sectionResults, rootConfig, options);
  doc.save(`${safeFileName(options.templateName || 'Report_Pack')}_Pack.pdf`);
  return doc;
};

/**
 * Generates a clean styled `.xlsx` lookup template pre-populated with unique keys
 * in row 1 header layout so users can fill in target/intake numbers and upload straight back.
 */
export const exportLookupTemplateXlsx = async (columns = [], rows = [], fileName = 'Lookup_Intake_Template') => {
  const safeCols = columns.length > 0 ? columns : ['Key', 'Approved Intake'];
  const colDefs = safeCols.map((c, idx) => ({
    id: `lk_${idx}`,
    label: c,
    kind: 'field',
    field: c,
    width: Math.max(18, Math.min(44, c.length + 8)),
    align: idx === safeCols.length - 1 ? 'right' : 'left',
    format: idx === safeCols.length - 1 ? 'integer' : 'text',
    summary: 'none',
    visible: true
  }));

  const styles = createOoxmlStyleRegistry({
    tableTheme: { headerBg: '#0f766e', headerColor: '#ffffff', borderColor: '#cbd5e1', borderStyle: 'grid', zebra: true, zebraBg: '#f8fafc', fontSize: 9.5 }
  });
  const sst = createSharedStrings();
  const rowsXml = [
    '<row r="1" ht="24" customHeight="1">' +
      colDefs.map((c, i) => makeStringCell(`${colIndexToLetter(i)}1`, c.label, styles.tableHeaderStyle, sst)).join('') +
    '</row>'
  ];

  rows.forEach((row, idx) => {
    const r = idx + 2;
    const zebra = idx % 2 === 1;
    rowsXml.push(
      `<row r="${r}" ht="19" customHeight="1">` +
      colDefs.map((c, ci) =>
        makeStringCell(`${colIndexToLetter(ci)}${r}`, row[c.field] ?? '', styles.getBodyCellStyle({ col: c, zebra, forceText: c.format === 'text' }), sst)
      ).join('') +
      '</row>'
    );
  });

  const colWidths = colDefs.map((c) => Math.max(16, Math.min(48, c.width)));
  const sheetXml = buildWorksheetXml({
    rowsXml,
    colWidths,
    merges: [],
    freezeRow: 1,
    autoFilterRef: `A1:${colIndexToLetter(colDefs.length - 1)}${Math.max(1, rows.length + 1)}`,
    orientation: 'landscape',
    paperSize: 9,
    rowCount: rows.length + 1,
    colCount: colDefs.length
  });

  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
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
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
    '</Relationships>'
  );
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Intake_Master" sheetId="1" r:id="rId1"/></sheets>' +
    '</workbook>'
  );
  zip.file('xl/styles.xml', styles.buildXml());
  zip.file('xl/sharedStrings.xml', sst.buildXml());
  zip.file('xl/worksheets/sheet1.xml', sheetXml);

  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
  triggerBlobDownload(blob, `${safeFileName(fileName)}.xlsx`);
};
