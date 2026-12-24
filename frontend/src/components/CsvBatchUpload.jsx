import React, { useRef, useState } from 'react';
import {
  AlertCircle,
  Calendar,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  Files,
  FolderArchive,
  Upload,
} from 'lucide-react';
import { generateBatchReports, parseCsvFile, triggerBlobDownload } from '../api';

function getTodayDDMMYYYY() {
  const d = new Date();
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

export default function CsvBatchUpload({ onPreviewPatient, onPreviewCombined }) {
  const fileInputRef = useRef(null);
  const [csvInfo, setCsvInfo] = useState(null);
  const [selectedFileName, setSelectedFileName] = useState('');
  const [sharedDate, setSharedDate] = useState(getTodayDDMMYYYY);
  const [outputFormat, setOutputFormat] = useState('combined_docx');
  const [parsing, setParsing] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [error, setError] = useState('');
  const [activeRowNumber, setActiveRowNumber] = useState(null);

  const previewRowWithDate = (row, dateVal = sharedDate) => {
    onPreviewPatient({
      ...row,
      collection_date: row.collection_date || dateVal,
      report_date: row.report_date || dateVal,
    });
  };

  const handleFile = async (file) => {
    if (!file) return;
    setError('');
    setParsing(true);
    setSelectedFileName(file.name);
    setActiveRowNumber(null);

    try {
      const parsed = await parseCsvFile(file);
      setCsvInfo(parsed);
      const effectiveDate = parsed.detected_date || sharedDate;
      if (parsed.detected_date) {
        setSharedDate(parsed.detected_date);
      }
      const firstValid = parsed.rows.find((r) => r.valid);
      if (firstValid) {
        setActiveRowNumber(firstValid.row_number);
        previewRowWithDate(firstValid, effectiveDate);
      }
    } catch (err) {
      setCsvInfo(null);
      setError(err.message || 'Failed to parse CSV');
    } finally {
      setParsing(false);
    }
  };

  const validPatients =
    csvInfo?.rows
      .filter((r) => r.valid)
      .map((r) => ({
        name: r.name,
        age: r.age,
        gender: r.gender ?? '',
        blood_group: r.blood_group || 'O+',
        report_type: r.report_type || 'blood_group',
        test_value: r.test_value || undefined,
        referral_doctor: r.referral_doctor || 'SELF',
        sample_id: r.sample_id || undefined,
        collection_date: r.collection_date || sharedDate || undefined,
        report_date: r.report_date || sharedDate || undefined,
      })) || [];

  const handleGenerateAndDownload = async () => {
    if (validPatients.length === 0) return;
    setError('');
    setGenerating(true);
    try {
      const { blob, filename } = await generateBatchReports(validPatients, outputFormat, sharedDate);
      triggerBlobDownload(blob, filename);
    } catch (err) {
      setError(err.message || 'Failed to generate batch reports');
    } finally {
      setGenerating(false);
    }
  };

  const previewLimit = validPatients.length > 15 ? 10 : validPatients.length;

  const handlePreviewCombined = async () => {
    if (validPatients.length === 0) return;
    setError('');
    setGenerating(true);
    try {
      const slice = validPatients.slice(0, previewLimit);
      const { blob, filename } = await generateBatchReports(slice, 'combined_docx', sharedDate);
      onPreviewCombined(blob, filename, slice.length, validPatients.length, slice, sharedDate);
    } catch (err) {
      setError(err.message || 'Failed to preview combined Word file');
    } finally {
      setGenerating(false);
    }
  };

  return (
    <div className="card form-card">
      <div className="card-header">
        <div>
          <h2>Batch Generate from CSV</h2>
          <p>
            Upload a CSV with <code>Name</code>, <code>Age</code>, <code>M/F</code> (or{' '}
            <code>Gender/Age</code>), and <code>Blood Group</code>.
          </p>
        </div>
        <a
          className="btn btn-ghost btn-sm"
          href="/api/csv/template"
          download="locus_patient_template.csv"
        >
          <Download size={14} />
          <span>CSV Template</span>
        </a>
      </div>

      <div className="form-field mb-12">
        <label htmlFor="shared-report-date">
          <Calendar size={15} />
          <span>Report Date (Same for all patients)</span>
        </label>
        <input
          id="shared-report-date"
          type="text"
          placeholder="DD/MM/YYYY (e.g. 27/11/2026)"
          value={sharedDate}
          onChange={(e) => {
            const nextDate = e.target.value;
            setSharedDate(nextDate);
            if (csvInfo && activeRowNumber !== null) {
              const active = csvInfo.rows.find((r) => r.row_number === activeRowNumber && r.valid);
              if (active) previewRowWithDate(active, nextDate);
            }
          }}
        />
      </div>

      <div
        className="dropzone"
        onClick={() => fileInputRef.current?.click()}
        onDragOver={(e) => e.preventDefault()}
        onDrop={(e) => {
          e.preventDefault();
          const file = e.dataTransfer.files?.[0];
          if (file) handleFile(file);
        }}
      >
        <input
          ref={fileInputRef}
          type="file"
          accept=".csv,text/csv"
          hidden
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) handleFile(file);
            e.target.value = '';
          }}
        />
        <Upload size={26} className="icon-brand" />
        <div>
          <strong>{selectedFileName || 'Click or drop a CSV file here'}</strong>
          <span>
            Updates Name, Age, Gender, Blood Group &amp; Shared Date (ignores extra columns)
          </span>
        </div>
      </div>

      {error && (
        <div className="alert alert-error">
          <AlertCircle size={16} />
          <span>{error}</span>
        </div>
      )}

      {parsing && <p className="muted-note">Parsing CSV rows...</p>}

      {csvInfo && (
        <>
          <div className="csv-summary">
            <span className="badge badge-neutral">
              <FileSpreadsheet size={14} />
              Total rows: {csvInfo.total_rows}
            </span>
            <span className="badge badge-success">
              <CheckCircle2 size={14} />
              Valid: {csvInfo.valid_count}
            </span>
            {csvInfo.invalid_count > 0 && (
              <span className="badge badge-warn">
                <AlertCircle size={14} />
                Skipped/Invalid: {csvInfo.invalid_count}
              </span>
            )}
          </div>

          <div className="csv-table-wrap">
            <table className="csv-table">
              <thead>
                <tr>
                  <th>#</th>
                  <th>Name</th>
                  <th>Age / Gender</th>
                  <th>Blood Group</th>
                  <th>Status</th>
                  <th>Preview</th>
                </tr>
              </thead>
              <tbody>
                {csvInfo.rows.map((row) => (
                  <tr
                    key={row.row_number}
                    className={`${!row.valid ? 'row-invalid' : ''} ${
                      activeRowNumber === row.row_number ? 'row-active' : ''
                    }`}
                  >
                    <td>{row.row_number}</td>
                    <td>{row.name || '—'}</td>
                    <td>{row.age ? (row.gender ? `${row.age} / ${row.gender}` : row.age) : '—'}</td>
                    <td>
                      <span className="bg-tag">
                        {row.blood_group || row.test_value || '—'}
                      </span>
                    </td>
                    <td>
                      {row.valid ? (
                        <span className="status-ok">Ready</span>
                      ) : (
                        <span className="status-err" title={row.error || ''}>
                          {row.error}
                        </span>
                      )}
                    </td>
                    <td>
                      <button
                        type="button"
                        className="btn-mini"
                        disabled={!row.valid}
                        onClick={() => {
                          setActiveRowNumber(row.row_number);
                          previewRowWithDate(row, sharedDate);
                        }}
                      >
                        <Eye size={13} />
                        <span>View</span>
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="format-selector">
            <label
              className={`format-option ${outputFormat === 'combined_docx' ? 'active' : ''}`}
            >
              <input
                type="radio"
                name="outputFormat"
                value="combined_docx"
                checked={outputFormat === 'combined_docx'}
                onChange={() => setOutputFormat('combined_docx')}
              />
              <Files size={18} />
              <div>
                <strong>Combined Word (.docx)</strong>
                <span>All {validPatients.length} reports in 1 Word file</span>
              </div>
            </label>

            <label
              className={`format-option ${outputFormat === 'combined_pdf' ? 'active' : ''}`}
            >
              <input
                type="radio"
                name="outputFormat"
                value="combined_pdf"
                checked={outputFormat === 'combined_pdf'}
                onChange={() => setOutputFormat('combined_pdf')}
              />
              <Files size={18} />
              <div>
                <strong>Combined PDF (.pdf)</strong>
                <span>All {validPatients.length} reports in 1 PDF file</span>
              </div>
            </label>

            <label className={`format-option ${outputFormat === 'zip_docx' ? 'active' : ''}`}>
              <input
                type="radio"
                name="outputFormat"
                value="zip_docx"
                checked={outputFormat === 'zip_docx'}
                onChange={() => setOutputFormat('zip_docx')}
              />
              <FolderArchive size={18} />
              <div>
                <strong>ZIP of Word (.docx)</strong>
                <span>Separate Word file per patient</span>
              </div>
            </label>

            <label className={`format-option ${outputFormat === 'zip_pdf' ? 'active' : ''}`}>
              <input
                type="radio"
                name="outputFormat"
                value="zip_pdf"
                checked={outputFormat === 'zip_pdf'}
                onChange={() => setOutputFormat('zip_pdf')}
              />
              <FolderArchive size={18} />
              <div>
                <strong>ZIP of PDF (.pdf)</strong>
                <span>Separate PDF file per patient</span>
              </div>
            </label>
          </div>

          <div className="form-actions">
            <button
              type="button"
              className="btn btn-secondary"
              disabled={validPatients.length === 0 || generating}
              onClick={handlePreviewCombined}
            >
              <Eye size={16} />
              <span>
                {validPatients.length > 15
                  ? `Preview First ${previewLimit} (of ${validPatients.length})`
                  : `Preview All (${validPatients.length})`}
              </span>
            </button>

            <button
              type="button"
              className="btn btn-primary"
              disabled={validPatients.length === 0 || generating}
              onClick={handleGenerateAndDownload}
            >
              <Download size={16} />
              <span>
                {generating
                  ? 'Generating...'
                  : `Generate ${validPatients.length} Report${validPatients.length === 1 ? '' : 's'}`}
              </span>
            </button>
          </div>
        </>
      )}
    </div>
  );
}
