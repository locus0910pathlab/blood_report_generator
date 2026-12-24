import React, { useCallback, useEffect, useState } from 'react';
import { Microscope, FileSpreadsheet, FileText, Settings2, Download } from 'lucide-react';
import {
  generateBatchReports,
  generateSingleDocx,
  generateSinglePdf,
  getTemplateInfo,
  triggerBlobDownload,
} from './api';
import SingleReportForm from './components/SingleReportForm';
import CsvBatchUpload from './components/CsvBatchUpload';
import DocxPreviewPane from './components/DocxPreviewPane';
import TemplateManagerModal from './components/TemplateManagerModal';

const INITIAL_PATIENT = {
  name: 'SAHIBA ANSARI',
  age: '13 Years',
  gender: 'Female',
  blood_group: 'B+',
  report_type: 'blood_group',
  referral_doctor: 'SELF',
  sample_id: '433',
  collection_date: '27/11/2026',
};

function toPayload(record) {
  return {
    name: record.name,
    age: record.age,
    gender: record.gender ?? 'Male',
    blood_group: record.blood_group || 'O+',
    report_type: record.report_type || 'blood_group',
    test_value: record.test_value || undefined,
    referral_doctor: record.referral_doctor || 'SELF',
    sample_id: record.sample_id || '433',
    collection_date: record.collection_date || undefined,
    report_date: record.report_date || undefined,
  };
}

export default function App() {
  const [activeTab, setActiveTab] = useState('single');
  const [patient, setPatient] = useState(INITIAL_PATIENT);
  const [autoPreview, setAutoPreview] = useState(true);

  const [previewBlob, setPreviewBlob] = useState(null);
  const [previewFilename, setPreviewFilename] = useState('');
  const [previewSubtitle, setPreviewSubtitle] = useState('');
  const [previewTarget, setPreviewTarget] = useState({ kind: 'single', record: INITIAL_PATIENT });
  const [previewLoading, setPreviewLoading] = useState(false);
  const [pdfLoading, setPdfLoading] = useState(false);
  const [previewError, setPreviewError] = useState('');

  const [templateInfo, setTemplateInfo] = useState(null);
  const [templateModalOpen, setTemplateModalOpen] = useState(false);

  const refreshTemplateInfo = useCallback(async () => {
    try {
      const info = await getTemplateInfo();
      setTemplateInfo(info);
    } catch {
      // Backend might still be starting
    }
  }, []);

  useEffect(() => {
    refreshTemplateInfo();
  }, [refreshTemplateInfo]);

  const fetchPatientPreview = useCallback(async (record) => {
    if (!record.name?.trim() || !record.age?.trim()) {
      return;
    }
    setPreviewLoading(true);
    setPreviewError('');
    try {
      const payload = toPayload(record);
      const { blob, filename } = await generateSingleDocx(payload);
      setPreviewBlob(blob);
      setPreviewFilename(filename);
      setPreviewTarget({ kind: 'single', record: payload });
      const valueSummary =
        payload.report_type === 'blood_group'
          ? payload.blood_group
          : `${payload.test_value} mg/dL`;
      const ageSummary = payload.gender ? `${payload.age} / ${payload.gender}` : payload.age;
      setPreviewSubtitle(`${payload.name} • ${ageSummary} • ${valueSummary}`);
    } catch (err) {
      setPreviewError(err.message || 'Failed to generate preview');
    } finally {
      setPreviewLoading(false);
    }
  }, []);

  useEffect(() => {
    if (activeTab !== 'single' || !autoPreview) return;
    if (!patient.name.trim() || !patient.age.trim()) {
      return;
    }

    const timer = setTimeout(() => {
      fetchPatientPreview(patient);
    }, 350);

    return () => clearTimeout(timer);
  }, [activeTab, autoPreview, patient, fetchPatientPreview]);

  const handleSingleDownload = async () => {
    setPreviewLoading(true);
    setPreviewError('');
    try {
      const payload = toPayload(patient);
      const { blob, filename } = await generateSingleDocx(payload);
      setPreviewBlob(blob);
      setPreviewFilename(filename);
      setPreviewTarget({ kind: 'single', record: payload });
      triggerBlobDownload(blob, filename);
    } catch (err) {
      setPreviewError(err.message || 'Failed to generate Word file');
    } finally {
      setPreviewLoading(false);
    }
  };

  const handleSingleDownloadPdf = async () => {
    setPdfLoading(true);
    setPreviewError('');
    try {
      const payload = toPayload(patient);
      const { blob, filename } = await generateSinglePdf(payload);
      triggerBlobDownload(blob, filename);
    } catch (err) {
      setPreviewError(err.message || 'Failed to generate PDF file');
    } finally {
      setPdfLoading(false);
    }
  };

  const handleDownloadCurrentPreview = () => {
    if (previewBlob && previewFilename) {
      triggerBlobDownload(previewBlob, previewFilename);
    }
  };

  const handleDownloadCurrentPreviewPdf = async () => {
    setPdfLoading(true);
    setPreviewError('');
    try {
      if (previewTarget.kind === 'batch') {
        const { blob, filename } = await generateBatchReports(
          previewTarget.patients,
          'combined_pdf',
          previewTarget.sharedDate
        );
        triggerBlobDownload(blob, filename);
      } else {
        const { blob, filename } = await generateSinglePdf(toPayload(previewTarget.record));
        triggerBlobDownload(blob, filename);
      }
    } catch (err) {
      setPreviewError(err.message || 'Failed to generate PDF file');
    } finally {
      setPdfLoading(false);
    }
  };

  const handleTemplateUpdated = (updated) => {
    setTemplateInfo(updated);
    if (activeTab === 'single') {
      fetchPatientPreview(patient);
    }
  };

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand">
          <div className="brand-icon">
            <Microscope size={20} />
          </div>
          <div>
            <h1>Locus Pathology Lab — Report Generator</h1>
            <span>Word (.docx) &amp; PDF Report Builder + CSV Batch Engine</span>
          </div>
        </div>

        <nav className="tab-switcher">
          <button
            type="button"
            className={`tab-btn ${activeTab === 'single' ? 'active' : ''}`}
            onClick={() => setActiveTab('single')}
          >
            <FileText size={16} />
            <span>Single Patient</span>
          </button>
          <button
            type="button"
            className={`tab-btn ${activeTab === 'batch' ? 'active' : ''}`}
            onClick={() => setActiveTab('batch')}
          >
            <FileSpreadsheet size={16} />
            <span>CSV Batch Upload</span>
          </button>
        </nav>

        <div className="topbar-actions">
          <a
            className="btn btn-outline"
            href="/api/csv/template"
            download="locus_patient_template.csv"
            title="Download blank CSV template"
          >
            <Download size={16} />
            <span>Download CSV Template</span>
          </a>

          <button
            type="button"
            className="btn btn-outline"
            onClick={() => setTemplateModalOpen(true)}
          >
            <Settings2 size={16} />
            <span>
              Template: {templateInfo?.mode === 'custom' ? 'Custom' : 'Locus Default'}
            </span>
          </button>
        </div>
      </header>

      <main className="workspace-grid">
        <section className="left-column">
          {activeTab === 'single' ? (
            <SingleReportForm
              patient={patient}
              onChange={setPatient}
              autoPreview={autoPreview}
              onToggleAutoPreview={setAutoPreview}
              onGeneratePreview={() => fetchPatientPreview(patient)}
              onDownload={handleSingleDownload}
              onDownloadPdf={handleSingleDownloadPdf}
              loading={previewLoading}
              pdfLoading={pdfLoading}
              hasPreview={Boolean(previewBlob)}
            />
          ) : (
            <CsvBatchUpload
              onPreviewPatient={(row) => fetchPatientPreview(row)}
              onPreviewCombined={(blob, filename, previewCount, totalCount, slice, sharedDate) => {
                setPreviewBlob(blob);
                setPreviewFilename(filename);
                setPreviewTarget({ kind: 'batch', patients: slice, sharedDate });
                setPreviewSubtitle(
                  previewCount < totalCount
                    ? `Combined preview (first ${previewCount} of ${totalCount} reports)`
                    : `Combined batch preview (${totalCount} patient reports)`
                );
              }}
            />
          )}
        </section>

        <section className="right-column">
          <DocxPreviewPane
            docxBlob={previewBlob}
            filename={previewFilename}
            subtitle={previewSubtitle}
            loading={previewLoading}
            pdfLoading={pdfLoading}
            error={previewError}
            onDownload={handleDownloadCurrentPreview}
            onDownloadPdf={handleDownloadCurrentPreviewPdf}
          />
        </section>
      </main>

      <TemplateManagerModal
        open={templateModalOpen}
        onClose={() => setTemplateModalOpen(false)}
        templateInfo={templateInfo}
        onTemplateUpdated={handleTemplateUpdated}
      />
    </div>
  );
}
