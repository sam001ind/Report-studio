import { useState, useMemo } from 'react';
import JSZip from 'jszip';
import { FileText, Layers, Download, Archive } from 'lucide-react';
import {
  inferOfficialExamTitle,
  groupCoursesBySubject
} from '../utils/adesSimulationHelpers';
import {
  generateOfficialCourseStatisticsPdf,
  generateSubjectCourseStatisticsPdf
} from '../utils/adesCourseReportPdf';

export default function SimulationPdfReportControls({
  courses = [],
  allCourses = [],
  programFilter = 'ALL',
  defaultTitleSuffix = '',
  onStatus = null
}) {
  const [reportExamTitle, setReportExamTitle] = useState('');
  const [reportLayout, setReportLayout] = useState('per-course');
  const [selectedSubject, setSelectedSubject] = useState('ALL');
  const [subjectPdfLayout, setSubjectPdfLayout] = useState('compact');
  const [isBundlingZip, setIsBundlingZip] = useState(false);

  const exportSource = useMemo(
    () => (courses.length > 0 ? courses : allCourses),
    [courses, allCourses]
  );

  const inferredExamTitle = useMemo(() => {
    const base = inferOfficialExamTitle(exportSource, programFilter);
    return defaultTitleSuffix ? `${base}${defaultTitleSuffix}` : base;
  }, [exportSource, programFilter, defaultTitleSuffix]);

  const subjectGroups = useMemo(
    () => groupCoursesBySubject(exportSource),
    [exportSource]
  );

  const activeSubjectCode = subjectGroups.some((g) => g.subjectCode === selectedSubject)
    ? selectedSubject
    : 'ALL';

  const resolveExamTitle = () =>
    reportExamTitle.trim() || (defaultTitleSuffix ? inferredExamTitle : '');

  const notify = (text, type = 'info') => {
    if (typeof onStatus === 'function') {
      onStatus(text, type);
    }
  };

  const handleExportOfficialCoursePdf = () => {
    if (!exportSource || exportSource.length === 0) {
      notify('No course simulation data available for PDF report. Please upload a source file first.', 'error');
      return;
    }
    try {
      const result = generateOfficialCourseStatisticsPdf(exportSource, {
        examTitle: resolveExamTitle(),
        programFilter,
        layout: reportLayout
      });
      notify(
        `Downloaded ${result.fileName} (${result.rowCount} course${result.rowCount === 1 ? '' : 's'}, ${result.pageCount} page${result.pageCount === 1 ? '' : 's'}).`,
        'success'
      );
    } catch (err) {
      console.error('Official Course PDF export failed:', err);
      notify(`Failed to export Course PDF: ${err.message}`, 'error');
    }
  };

  const handleExportSubjectPdf = () => {
    if (!exportSource || exportSource.length === 0) {
      notify('No course simulation data available for Subject PDF report. Please upload a source file first.', 'error');
      return;
    }
    try {
      const result = generateSubjectCourseStatisticsPdf(exportSource, {
        subjectCode: activeSubjectCode,
        examTitle: resolveExamTitle(),
        programFilter,
        layout: subjectPdfLayout
      });
      notify(
        `Downloaded ${result.fileName} (${result.subjectCount} subject${result.subjectCount === 1 ? '' : 's'}, ${result.rowCount} course${result.rowCount === 1 ? '' : 's'}, ${result.pageCount} page${result.pageCount === 1 ? '' : 's'}).`,
        'success'
      );
    } catch (err) {
      console.error('Subject PDF export failed:', err);
      notify(`Failed to export Subject PDF: ${err.message}`, 'error');
    }
  };

  const handleExportAllSubjectsZip = async () => {
    if (!subjectGroups || subjectGroups.length === 0) {
      notify('No subjects available to bundle into ZIP. Please upload a source file first.', 'error');
      return;
    }
    setIsBundlingZip(true);
    try {
      const zip = new JSZip();
      subjectGroups.forEach((group) => {
        const res = generateSubjectCourseStatisticsPdf(group.courses, {
          subjectCode: group.subjectCode,
          examTitle: resolveExamTitle(),
          programFilter,
          layout: subjectPdfLayout,
          autoSave: false
        });
        zip.file(res.fileName, res.doc.output('arraybuffer'));
      });
      const blob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = 'ADES_Subject_Statistics_PDFs.zip';
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      notify(
        `Downloaded ADES_Subject_Statistics_PDFs.zip (${subjectGroups.length} individual subject PDFs).`,
        'success'
      );
    } catch (err) {
      console.error('Subject PDF ZIP export failed:', err);
      notify(`Failed to export Subject PDFs ZIP: ${err.message}`, 'error');
    } finally {
      setIsBundlingZip(false);
    }
  };

  if (exportSource.length === 0) {
    return null;
  }

  return (
    <div style={{ background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '8px', padding: '12px 14px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
          <FileText size={16} color="#6366f1" />
          <div>
            <div style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
              Kannur University Official Course Statistics Report (.pdf)
            </div>
            <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
              Generates bordered Examination Branch report with +1 to +10 pass counts, ESE/Total Min marks, Absent &amp; Malpractice ({exportSource.length} course{exportSource.length === 1 ? '' : 's'}).
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <input
            type="text"
            aria-label="Statistics report exam heading"
            placeholder={inferredExamTitle}
            value={reportExamTitle}
            onChange={(e) => setReportExamTitle(e.target.value)}
            style={{ width: '260px', padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)' }}
          />
          <select
            aria-label="PDF report layout"
            value={reportLayout}
            onChange={(e) => setReportLayout(e.target.value)}
            style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)' }}
          >
            <option value="per-course">1 Course per Page (Official)</option>
            <option value="compact">Compact Multi-Course Table</option>
          </select>
          <button
            type="button"
            onClick={handleExportOfficialCoursePdf}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              fontSize: '12px',
              padding: '7px 13px',
              background: '#6366f1',
              color: 'white',
              border: 'none',
              borderRadius: '6px',
              fontWeight: 700,
              cursor: 'pointer'
            }}
          >
            <FileText size={13} /> Download Course PDF
          </button>
        </div>
      </div>

      <div style={{ borderTop: '1px dashed var(--line)', paddingTop: '10px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
          <Layers size={16} color="#0d9488" />
          <div>
            <div style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
              Subject-Wise Statistics Report (.pdf)
            </div>
            <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
              Filter &amp; export PDFs grouped by course code subject stem (e.g. KU5DSC<strong>AAM</strong>301 → AAM). {subjectGroups.length} subject{subjectGroups.length === 1 ? '' : 's'} detected.
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <select
            aria-label="Select subject for PDF report"
            value={activeSubjectCode}
            onChange={(e) => setSelectedSubject(e.target.value)}
            style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', maxWidth: '300px' }}
          >
            <option value="ALL">All Subjects — Grouped ({subjectGroups.length} subjects)</option>
            {subjectGroups.map((g) => (
              <option key={g.subjectCode} value={g.subjectCode}>
                {g.displayLabel} ({g.courses.length})
              </option>
            ))}
          </select>
          <select
            aria-label="Subject PDF report layout"
            value={subjectPdfLayout}
            onChange={(e) => setSubjectPdfLayout(e.target.value)}
            style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)' }}
          >
            <option value="compact">Grouped Subject Table</option>
            <option value="per-course">1 Course per Page</option>
          </select>
          <button
            type="button"
            onClick={handleExportSubjectPdf}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              fontSize: '12px',
              padding: '7px 13px',
              background: '#0d9488',
              color: 'white',
              border: 'none',
              borderRadius: '6px',
              fontWeight: 700,
              cursor: 'pointer'
            }}
          >
            <Download size={13} /> Download Subject PDF
          </button>
          {subjectGroups.length > 1 && (
            <button
              type="button"
              disabled={isBundlingZip}
              onClick={handleExportAllSubjectsZip}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px',
                fontSize: '12px',
                padding: '7px 12px',
                background: 'transparent',
                color: 'var(--teal-ink, #0d9488)',
                border: '1px solid #0d9488',
                borderRadius: '6px',
                fontWeight: 700,
                cursor: isBundlingZip ? 'wait' : 'pointer',
                opacity: isBundlingZip ? 0.65 : 1
              }}
            >
              <Archive size={13} /> {isBundlingZip ? 'Bundling...' : 'All Subjects (.zip)'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
