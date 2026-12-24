import React from 'react';
import { Eye, Download, RefreshCw, User, Calendar, Droplet, Hash, Stethoscope } from 'lucide-react';

const BLOOD_GROUPS = ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-'];

export default function SingleReportForm({
  patient,
  onChange,
  autoPreview,
  onToggleAutoPreview,
  onGeneratePreview,
  onDownload,
  onDownloadPdf,
  loading,
  pdfLoading,
  hasPreview,
}) {
  const isValid =
    patient.name.trim().length > 0 &&
    patient.age.trim().length > 0 &&
    patient.blood_group.trim().length > 0;

  const updateField = (field, value) => {
    onChange({ ...patient, [field]: value });
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    if (isValid) {
      onGeneratePreview();
    }
  };

  return (
    <form className="card form-card" onSubmit={handleSubmit}>
      <div className="card-header">
        <div>
          <h2>Locus Pathology Lab — Blood Group</h2>
          <p>Enter patient details to update and preview the Word report.</p>
        </div>
        <label className="toggle-pill" title="Automatically refresh Word preview as you type">
          <input
            type="checkbox"
            checked={autoPreview}
            onChange={(e) => onToggleAutoPreview(e.target.checked)}
          />
          <span>Live Preview</span>
        </label>
      </div>

      <div className="form-grid">
        <div className="form-field">
          <label htmlFor="patient-name">
            <User size={15} />
            <span>Patient Name *</span>
          </label>
          <input
            id="patient-name"
            type="text"
            placeholder="e.g., MR. SUNIL BAJIRAO JAGTAP"
            value={patient.name}
            onChange={(e) => updateField('name', e.target.value)}
            required
          />
        </div>

        <div className="form-row-2">
          <div className="form-field">
            <label htmlFor="patient-age">
              <Calendar size={15} />
              <span>Age *</span>
            </label>
            <input
              id="patient-age"
              type="text"
              placeholder="e.g., 56 Years"
              value={patient.age}
              onChange={(e) => updateField('age', e.target.value)}
              required
            />
          </div>

          <div className="form-field">
            <label htmlFor="patient-gender">
              <User size={15} />
              <span>Gender</span>
            </label>
            <select
              id="patient-gender"
              value={patient.gender}
              onChange={(e) => updateField('gender', e.target.value)}
            >
              <option value="Male">Male</option>
              <option value="Female">Female</option>
              <option value="Other">Other</option>
              <option value="">Not specified (No prefix)</option>
            </select>
          </div>
        </div>

        <div className="form-field">
          <label>
            <Droplet size={15} />
            <span>Blood Group *</span>
          </label>
          <div className="blood-group-grid">
            {BLOOD_GROUPS.map((bg) => (
              <button
                key={bg}
                type="button"
                className={`bg-pill ${patient.blood_group === bg ? 'active' : ''}`}
                onClick={() => updateField('blood_group', bg)}
              >
                {bg}
              </button>
            ))}
          </div>
          <input
            id="patient-blood-group"
            type="text"
            className="mt-8"
            placeholder="Or enter custom blood group"
            value={patient.blood_group}
            onChange={(e) => updateField('blood_group', e.target.value)}
            required
          />
        </div>

        <div className="form-row-2">
          <div className="form-field">
            <label htmlFor="referral-doctor">
              <Stethoscope size={15} />
              <span>Referral Doctor</span>
            </label>
            <input
              id="referral-doctor"
              type="text"
              placeholder="SELF"
              value={patient.referral_doctor}
              onChange={(e) => updateField('referral_doctor', e.target.value)}
            />
          </div>

          <div className="form-field">
            <label htmlFor="sample-id">
              <Hash size={15} />
              <span>Pt. ID (Barcode)</span>
            </label>
            <input
              id="sample-id"
              type="text"
              placeholder="433"
              value={patient.sample_id}
              onChange={(e) => updateField('sample_id', e.target.value)}
            />
          </div>
        </div>

        <div className="form-field">
          <label htmlFor="collection-date">
            <Calendar size={15} />
            <span>Collection Date</span>
          </label>
          <input
            id="collection-date"
            type="text"
            placeholder="27/11/2026"
            value={patient.collection_date}
            onChange={(e) => updateField('collection_date', e.target.value)}
          />
        </div>
      </div>

      <div className="form-actions">
        <button
          type="submit"
          className="btn btn-secondary"
          disabled={!isValid || loading}
        >
          {loading ? <RefreshCw size={16} className="spin" /> : <Eye size={16} />}
          <span>Generate Word &amp; Preview</span>
        </button>

        <button
          type="button"
          className="btn btn-primary"
          disabled={!isValid || loading}
          onClick={onDownload}
        >
          <Download size={16} />
          <span>{hasPreview ? 'Download .docx' : 'Generate .docx'}</span>
        </button>

        <button
          type="button"
          className="btn btn-outline"
          disabled={!isValid || loading || pdfLoading}
          onClick={onDownloadPdf}
        >
          <Download size={16} />
          <span>{pdfLoading ? 'Generating PDF...' : 'Download .pdf'}</span>
        </button>
      </div>
    </form>
  );
}
