async function handleError(res) {
  let detail = `Request failed (${res.status})`;
  try {
    const data = await res.json();
    if (data?.detail) {
      detail = typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail);
    }
  } catch {
    // ignore JSON parse failure
  }
  throw new Error(detail);
}

export async function getTemplateInfo() {
  const res = await fetch('/api/template');
  if (!res.ok) await handleError(res);
  return res.json();
}

export async function uploadCustomTemplate(file) {
  const formData = new FormData();
  formData.append('file', file);
  const res = await fetch('/api/template/upload', {
    method: 'POST',
    body: formData,
  });
  if (!res.ok) await handleError(res);
  return res.json();
}

export async function resetCustomTemplate() {
  const res = await fetch('/api/template/reset', { method: 'POST' });
  if (!res.ok) await handleError(res);
  return res.json();
}

export async function generateSingleDocx(patient) {
  const res = await fetch('/api/generate/single', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(patient),
  });
  if (!res.ok) await handleError(res);
  const blob = await res.blob();
  const filename =
    res.headers.get('X-Suggested-Filename') ||
    `Blood_Group_Report_${patient.name.replace(/\s+/g, '_')}.docx`;
  return { blob, filename };
}

export async function generateSinglePdf(patient) {
  const res = await fetch('/api/generate/single/pdf', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(patient),
  });
  if (!res.ok) await handleError(res);
  const blob = await res.blob();
  const filename =
    res.headers.get('X-Suggested-Filename') ||
    `Blood_Group_Report_${patient.name.replace(/\s+/g, '_')}.pdf`;
  return { blob, filename };
}

export async function parseCsvFile(file) {
  const formData = new FormData();
  formData.append('file', file);
  const res = await fetch('/api/csv/parse', {
    method: 'POST',
    body: formData,
  });
  if (!res.ok) await handleError(res);
  return res.json();
}

export async function generateBatchReports(patients, outputFormat, sharedDate = '') {
  const res = await fetch('/api/generate/batch', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      patients,
      output_format: outputFormat,
      shared_date: sharedDate?.trim() || undefined,
    }),
  });
  if (!res.ok) await handleError(res);
  const blob = await res.blob();
  const fallbackMap = {
    zip_docx: 'blood_group_reports.zip',
    combined_docx: 'blood_group_reports_combined.docx',
    combined_pdf: 'blood_group_reports_combined.pdf',
    zip_pdf: 'blood_group_reports_pdf.zip',
  };
  const filename =
    res.headers.get('X-Suggested-Filename') ||
    fallbackMap[outputFormat] ||
    'blood_group_reports_combined.docx';
  return { blob, filename };
}

export function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
