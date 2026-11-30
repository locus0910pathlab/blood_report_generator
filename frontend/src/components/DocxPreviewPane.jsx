import React, { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import { Download, FileText, Loader2, ZoomIn, ZoomOut } from 'lucide-react';

export default function DocxPreviewPane({
  docxBlob,
  filename,
  loading,
  error,
  onDownload,
  onDownloadPdf,
  pdfLoading,
  subtitle,
}) {
  const containerRef = useRef(null);
  const [zoom, setZoom] = useState(0.85);
  const [renderError, setRenderError] = useState('');

  useEffect(() => {
    let cancelled = false;
    const container = containerRef.current;
    if (!container) return;

    if (!docxBlob) {
      container.innerHTML = '';
      setRenderError('');
      return;
    }

    setRenderError('');
    container.innerHTML = '';

    renderAsync(docxBlob, container, null, {
      className: 'docx-rendered',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      experimental: false,
      useBase64URL: true,
    }).catch((err) => {
      if (!cancelled) {
        setRenderError(err?.message || 'Unable to render .docx preview');
      }
    });

    return () => {
      cancelled = true;
    };
  }, [docxBlob]);

  return (
    <div className="preview-panel">
      <div className="preview-toolbar">
        <div className="preview-title-group">
          <FileText size={18} className="icon-red" />
          <div>
            <h3>Word Document Preview</h3>
            {subtitle && <span className="preview-subtitle">{subtitle}</span>}
          </div>
        </div>

        <div className="preview-controls">
          <div className="zoom-controls">
            <button
              type="button"
              className="btn-icon"
              onClick={() => setZoom((z) => Math.max(0.5, Number((z - 0.1).toFixed(2))))}
              title="Zoom out"
            >
              <ZoomOut size={16} />
            </button>
            <span className="zoom-label">{Math.round(zoom * 100)}%</span>
            <button
              type="button"
              className="btn-icon"
              onClick={() => setZoom((z) => Math.min(1.4, Number((z + 0.1).toFixed(2))))}
              title="Zoom in"
            >
              <ZoomIn size={16} />
            </button>
          </div>

          <button
            type="button"
            className="btn btn-primary"
            disabled={!docxBlob || loading}
            onClick={onDownload}
          >
            <Download size={16} />
            <span>Download .docx</span>
          </button>

          {onDownloadPdf && (
            <button
              type="button"
              className="btn btn-secondary"
              disabled={!docxBlob || loading || pdfLoading}
              onClick={onDownloadPdf}
            >
              <Download size={16} />
              <span>{pdfLoading ? 'Creating PDF...' : 'Download .pdf'}</span>
            </button>
          )}
        </div>
      </div>

      <div className="preview-viewport">
        {loading && (
          <div className="preview-overlay">
            <Loader2 size={28} className="spin" />
            <span>Generating Word document preview...</span>
          </div>
        )}

        {(error || renderError) && (
          <div className="preview-empty error-box">
            <p>{error || renderError}</p>
          </div>
        )}

        {!docxBlob && !loading && !error && (
          <div className="preview-empty">
            <FileText size={40} strokeWidth={1.4} />
            <h4>No Preview Generated Yet</h4>
            <p>
              Enter patient details and click <strong>Generate Word &amp; Preview</strong> to inspect
              the exact Word file before downloading.
            </p>
          </div>
        )}

        <div
          className="docx-zoom-stage"
          style={{
            transform: `scale(${zoom})`,
            transformOrigin: 'top center',
            display: docxBlob ? 'block' : 'none',
          }}
        >
          <div ref={containerRef} className="docx-host" />
        </div>
      </div>

      {filename && docxBlob && (
        <div className="preview-footer">
          <span>Ready file: <strong>{filename}</strong></span>
        </div>
      )}
    </div>
  );
}
