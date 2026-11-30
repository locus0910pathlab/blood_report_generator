import React, { useRef, useState } from 'react';
import { Download, RotateCcw, Upload, X, CheckCircle2, AlertCircle } from 'lucide-react';
import { resetCustomTemplate, uploadCustomTemplate } from '../api';

export default function TemplateManagerModal({
  open,
  onClose,
  templateInfo,
  onTemplateUpdated,
}) {
  const inputRef = useRef(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');

  if (!open) return null;

  const handleUpload = async (file) => {
    if (!file) return;
    setError('');
    setBusy(true);
    try {
      const updated = await uploadCustomTemplate(file);
      onTemplateUpdated(updated);
    } catch (err) {
      setError(err.message || 'Failed to upload template');
    } finally {
      setBusy(false);
    }
  };

  const handleReset = async () => {
    setError('');
    setBusy(true);
    try {
      const updated = await resetCustomTemplate();
      onTemplateUpdated(updated);
    } catch (err) {
      setError(err.message || 'Failed to reset template');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>Word Template Settings</h3>
            <p>Use the built-in template or upload your own exact .docx template.</p>
          </div>
          <button type="button" className="btn-icon" onClick={onClose}>
            <X size={18} />
          </button>
        </div>

        <div className="template-status-box">
          <div>
            <span className="muted-label">Active Template</span>
            <div className="template-name-row">
              <strong>{templateInfo?.filename || 'default_blood_group_report.docx'}</strong>
              <span
                className={`badge ${
                  templateInfo?.mode === 'custom' ? 'badge-success' : 'badge-neutral'
                }`}
              >
                {templateInfo?.mode === 'custom' ? 'Custom Template' : 'Built-in Default'}
              </span>
            </div>
          </div>

          {templateInfo?.placeholders_found?.length > 0 && (
            <div className="placeholder-list">
              <CheckCircle2 size={14} className="icon-green" />
              <span>Detected fields: {templateInfo.placeholders_found.join(', ')}</span>
            </div>
          )}

          {templateInfo?.page_count_in_source > 1 && (
            <div className="placeholder-list">
              <span>
                Multi-copy source detected ({templateInfo.page_count_in_source} pages) — page 1 will
                be used as the per-patient layout.
              </span>
            </div>
          )}
        </div>

        <div className="info-callout">
          <strong>Tip for custom .docx files:</strong> Put{' '}
          <code>{'{{name}}'}</code>, <code>{'{{age}}'}</code>, and{' '}
          <code>{'{{blood_group}}'}</code> anywhere in your Word file (or use label-value table
          cells like <em>Name | Value</em>), and upload it here.
        </div>

        {error && (
          <div className="alert alert-error">
            <AlertCircle size={16} />
            <span>{error}</span>
          </div>
        )}

        <input
          ref={inputRef}
          type="file"
          accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
          hidden
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) handleUpload(file);
            e.target.value = '';
          }}
        />

        <div className="modal-actions">
          <a
            className="btn btn-ghost"
            href="/api/template/download"
            download={templateInfo?.filename || 'template.docx'}
          >
            <Download size={16} />
            <span>Download Current</span>
          </a>

          {templateInfo?.mode === 'custom' && (
            <button
              type="button"
              className="btn btn-ghost"
              disabled={busy}
              onClick={handleReset}
            >
              <RotateCcw size={16} />
              <span>Reset to Default</span>
            </button>
          )}

          <button
            type="button"
            className="btn btn-primary"
            disabled={busy}
            onClick={() => inputRef.current?.click()}
          >
            <Upload size={16} />
            <span>{busy ? 'Uploading...' : 'Upload .docx Template'}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
