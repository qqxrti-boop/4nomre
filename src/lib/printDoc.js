export const OBSERVATION_CRITERIA = [
  { key: 'c1', label: '1. Dərsin təlim nəticəsi və qiymətləndirmə meyarlarının elan edilməsi' },
  { key: 'c2', label: '2. Dərsin planlaşdırılması və mərhələlərin məntiqi ardıcıllığı' },
  { key: 'c3', label: '3. Mövzunun elmi dəqiqliyi və əlçatan izahı' },
  { key: 'c4', label: '4. Fəal / interaktiv təlim üsullarından istifadə' },
  { key: 'c5', label: '5. Differensial yanaşma və bütün şagirdlərin cəlb olunması' },
  { key: 'c6', label: '6. Şagirdlərdə tənqidi və yaradıcı təfəkkürün inkişafı' },
  { key: 'c7', label: '7. Formativ qiymətləndirmə və vaxtında əks-əlaqə' },
  { key: 'c8', label: '8. Resurslardan, İKT və əyani vəsaitlərdən səmərəli istifadə' },
  { key: 'c9', label: '9. Sinfin idarə olunması və müsbət öyrənmə mühiti' },
  { key: 'c10', label: '10. Vaxtın səmərəli bölgüsü' },
  { key: 'c11', label: '11. Dərsin yekunu, refleksiya və ev tapşırığının aydınlığı' },
];

export function escHtml(str) {
  return String(str || '').replace(/[&<>"']/g, (m) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]
  ));
}

export function buildObservationLandscapeHtml(obs, schoolName = 'Quba şəhər H. Hüseynov adına 4 nömrəli məktəb-lisey') {
  const cs = obs.criteria_scores || {};
  const rowsHtml = Array.isArray(cs.criteria) && cs.criteria.length > 0
    ? cs.criteria.map((c) => `
      <tr>
        <td style="width:25%;font-weight:bold;vertical-align:top;">${escHtml(c.id)}. ${escHtml(c.title)}</td>
        <td style="width:9%;text-align:center;font-weight:bold;vertical-align:top;">${escHtml(c.level || '—')}</td>
        <td style="width:34%;vertical-align:top;">${escHtml(c.note || '—')}</td>
        <td style="width:32%;vertical-align:top;">${escHtml(c.direction || '—')}</td>
      </tr>
    `).join('')
    : OBSERVATION_CRITERIA.map((c) => {
        const val = cs[c.key] || {};
        const ratingText = val.rating ? `${val.rating} / 4` : '—';
        return `
          <tr>
            <td style="width:25%;font-weight:bold;vertical-align:top;">${escHtml(c.label)}</td>
            <td style="width:9%;text-align:center;font-weight:bold;vertical-align:top;">${escHtml(ratingText)}</td>
            <td style="width:34%;vertical-align:top;">${escHtml(val.note || '—')}</td>
            <td style="width:32%;vertical-align:top;">${escHtml(val.recommendation || '—')}</td>
          </tr>
        `;
      }).join('');

  return `
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
    <head>
      <meta charset="utf-8" />
      <title>Dərs Müşahidəsi — ${escHtml(obs.class_name || '')} (${escHtml(obs.subject || '')})</title>
      <style>
        @page WordSection1 { size: 297mm 210mm; mso-page-orientation: landscape; margin: 12mm; }
        @page { size: A4 landscape; margin: 12mm; }
        div.WordSection1 { page: WordSection1; }
        body { font-family: Arial, sans-serif; font-size: 11px; color: #172B4D; margin: 0; padding: 12px; background: #fff; }
        table { width: 100%; border-collapse: collapse; margin-top: 8px; table-layout: fixed; }
        th, td { border: 1px solid #94a3b8; padding: 5px 7px; word-wrap: break-word; }
        .meta-grid { width: 100%; border-collapse: collapse; margin-bottom: 6px; }
        .meta-grid td { border: 1px solid #cbd5e1; padding: 4px 8px; font-size: 11px; }
        @media print {
          body { padding: 0; }
          .no-print-btn { display: none !important; }
        }
      </style>
    </head>
    <body>
      <div class="WordSection1">
        <h2 style="text-align:center;margin:0 0 8px 0;font-size:15px;">Dərs müşahidəsi və inkişaf istiqamətləri üzrə<br/>RUBRİK – MÜŞAHİDƏ FORMASI</h2>
        <table class="meta-grid">
          <tr>
            <td><strong>Məktəb:</strong> ${escHtml(schoolName)}</td>
            <td><strong>Tarix:</strong> ${escHtml(obs.observation_date || '—')}</td>
            <td><strong>Sinif / Fənn:</strong> ${escHtml(obs.class_name || '—')} • ${escHtml(obs.subject || '—')}</td>
          </tr>
          <tr>
            <td><strong>Müəllim:</strong> ${escHtml(obs.teacher?.full_name || obs.teacher_name || '—')}</td>
            <td><strong>Müşahidəçi:</strong> ${escHtml(obs.observer?.full_name || '—')}</td>
            <td><strong>Dərsin mövzusu:</strong> ${escHtml(obs.lesson_topic || '—')}</td>
          </tr>
          ${(cs.learning_outcome || cs.presented_criteria) ? `
          <tr>
            <td colspan="2"><strong>Təlim nəticəsi:</strong> ${escHtml(cs.learning_outcome || '—')}</td>
            <td><strong>Şagirdlərə təqdim edilən meyarlar:</strong> ${escHtml(cs.presented_criteria || '—')}</td>
          </tr>` : ''}
        </table>
        <table>
          <thead>
            <tr style="background:#EAF2FF;">
              <th style="width:25%;text-align:left;">№ / Meyar</th>
              <th style="width:9%;text-align:center;">Seçim (1–4)</th>
              <th style="width:34%;text-align:left;">Müşahidə qeydi / Konkret nümunə</th>
              <th style="width:32%;text-align:left;">Güclü tərəf / İnkişaf istiqaməti</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
        <table class="meta-grid" style="margin-top:8px;">
          <tr>
            <td style="width:50%;"><strong>Ümumi güclü tərəflər:</strong> ${escHtml(obs.strengths || '—')}</td>
            <td style="width:50%;"><strong>İnkişaf ehtiyacları:</strong> ${escHtml(obs.needs || '—')}</td>
          </tr>
          <tr>
            <td><strong>Növbəti diqqət nöqtəsi:</strong> ${escHtml(obs.recommendations || '—')}</td>
            <td><strong>Müəllimlə müzakirə qeydi:</strong> ${escHtml(cs.discussion_note || '—')}</td>
          </tr>
        </table>
        <p style="margin-top:16px;font-size:11px;">Müəllimin imzası: ________________________ &nbsp;&nbsp;&nbsp;&nbsp; Müşahidəçinin imzası: ________________________ &nbsp;&nbsp;&nbsp;&nbsp; Tarix: ____________</p>
      </div>
    </body></html>
  `;
}

export function buildObservationsSummaryHtml(obsList, schoolName = 'Quba şəhər H. Hüseynov adına 4 nömrəli məktəb-lisey') {
  const rows = (obsList || []).map((o, idx) => `
    <tr>
      <td style="text-align:center;">${idx + 1}</td>
      <td>${escHtml(o.observation_date || '—')}</td>
      <td><strong>${escHtml(o.class_name || '—')}</strong> • ${escHtml(o.subject || '—')}</td>
      <td>${escHtml(o.teacher?.full_name || o.teacher_name || '—')}</td>
      <td>${escHtml(o.observer?.full_name || '—')}</td>
      <td style="text-align:center;font-weight:bold;">${escHtml(o.rating ? `${o.rating}/5` : '—')}</td>
      <td>${escHtml(o.strengths || '—')}</td>
      <td>${escHtml(o.recommendations || '—')}</td>
    </tr>
  `).join('');

  return `
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
    <head>
      <meta charset="utf-8" />
      <title>Dərs Müşahidələri Jurnalı</title>
      <style>
        @page WordSection1 { size: 297mm 210mm; mso-page-orientation: landscape; margin: 12mm; }
        @page { size: A4 landscape; margin: 12mm; }
        div.WordSection1 { page: WordSection1; }
        body { font-family: Arial, sans-serif; font-size: 11px; color: #172B4D; margin: 0; padding: 12px; background: #fff; }
        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        th, td { border: 1px solid #94a3b8; padding: 6px 7px; vertical-align: top; }
        th { background: #EAF2FF; text-align: left; }
      </style>
    </head>
    <body>
      <div class="WordSection1">
        <h2 style="text-align:center;margin:0 0 4px 0;font-size:15px;">${escHtml(schoolName)}</h2>
        <h3 style="text-align:center;margin:0 0 10px 0;font-size:13px;color:#3478DB;">Dərs Müşahidələri Üzrə Ümumi Sənəd (${(obsList || []).length} müşahidə)</h3>
        <table>
          <thead>
            <tr>
              <th style="width:4%;text-align:center;">№</th>
              <th style="width:10%;">Tarix</th>
              <th style="width:14%;">Sinif / Fənn</th>
              <th style="width:15%;">Müəllim</th>
              <th style="width:14%;">Müşahidəçi</th>
              <th style="width:7%;text-align:center;">Bal</th>
              <th style="width:18%;">Güclü tərəflər</th>
              <th style="width:18%;">Tövsiyələr</th>
            </tr>
          </thead>
          <tbody>${rows || '<tr><td colspan="8" style="text-align:center;">Qeyd yoxdur</td></tr>'}</tbody>
        </table>
      </div>
    </body></html>
  `;
}

export function buildDocumentTableHtml({ title, subtitle = '', schoolName = 'Quba şəhər H. Hüseynov adına 4 nömrəli məktəb-lisey', headers = [], rows = [], landscape = true }) {
  const headHtml = headers.map((h) => `<th>${escHtml(h)}</th>`).join('');
  const bodyHtml = rows.map((r) => `<tr>${r.map((cell) => `<td>${escHtml(cell)}</td>`).join('')}</tr>`).join('');
  const pageSize = landscape ? 'A4 landscape' : 'A4 portrait';
  const wordSize = landscape ? '297mm 210mm; mso-page-orientation: landscape' : '210mm 297mm; mso-page-orientation: portrait';
  return `
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
    <head>
      <meta charset="utf-8" />
      <title>${escHtml(title)}</title>
      <style>
        @page WordSection1 { size: ${wordSize}; margin: 12mm; }
        @page { size: ${pageSize}; margin: 12mm; }
        div.WordSection1 { page: WordSection1; }
        body { font-family: Arial, sans-serif; font-size: 11px; color: #172B4D; margin: 0; padding: 14px; background: #fff; }
        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        th, td { border: 1px solid #94a3b8; padding: 6px 8px; text-align: left; }
        th { background: #EAF2FF; font-weight: bold; }
      </style>
    </head>
    <body>
      <div class="WordSection1">
        <div style="text-align:center;margin-bottom:10px;">
          <div style="font-size:12px;font-weight:bold;color:#475569;">${escHtml(schoolName)}</div>
          <h2 style="margin:4px 0;font-size:16px;">${escHtml(title)}</h2>
          ${subtitle ? `<div style="font-size:11px;color:#64748b;">${escHtml(subtitle)}</div>` : ''}
        </div>
        <table>
          <thead><tr>${headHtml}</tr></thead>
          <tbody>${bodyHtml || `<tr><td colspan="${headers.length || 1}" style="text-align:center;">Məlumat yoxdur</td></tr>`}</tbody>
        </table>
        <p style="margin-top:16px;font-size:10px;color:#64748b;">Çap tarixi: ${new Date().toLocaleDateString('az-AZ')}</p>
      </div>
    </body></html>
  `;
}

export function printCleanHtml(html) {
  if (typeof window === 'undefined') return;
  const win = window.open('', '_blank', 'width=1120,height=760');
  if (!win) {
    alert('Çap pəncərəsi bloklandı. Brauzerdə pop-up icazəsini aktiv edin.');
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
  setTimeout(() => { win.print(); }, 350);
}

export function downloadWordHtml(html, filename = 'Sened.doc') {
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename.endsWith('.doc') ? filename : `${filename}.doc`;
  a.click();
  URL.revokeObjectURL(url);
}

function loadHtml2Pdf() {
  return new Promise((resolve, reject) => {
    if (typeof window === 'undefined') return reject(new Error('No window'));
    if (window.html2pdf) return resolve(window.html2pdf);
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js';
    script.async = true;
    script.onload = () => (window.html2pdf ? resolve(window.html2pdf) : reject(new Error('html2pdf missing')));
    script.onerror = () => reject(new Error('CDN load failed'));
    document.head.appendChild(script);
  });
}

export async function downloadPdfFromHtml(html, filename = 'Sened.pdf', landscape = true) {
  const pdfName = filename.endsWith('.pdf') ? filename : `${filename}.pdf`;
  try {
    const html2pdf = await loadHtml2Pdf();
    const container = document.createElement('div');
    container.style.position = 'fixed';
    container.style.left = '-99999px';
    container.style.top = '0';
    container.style.width = landscape ? '1060px' : '760px';
    container.style.background = '#ffffff';
    const bodyMatch = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    const styleMatch = html.match(/<style[^>]*>([\s\S]*?)<\/style>/i);
    container.innerHTML = `${styleMatch ? `<style>${styleMatch[1]}</style>` : ''}${bodyMatch ? bodyMatch[1] : html}`;
    document.body.appendChild(container);
    await html2pdf()
      .set({
        margin: [8, 8, 8, 8],
        filename: pdfName,
        image: { type: 'jpeg', quality: 0.98 },
        html2canvas: { scale: 2, useCORS: true },
        jsPDF: { unit: 'mm', format: 'a4', orientation: landscape ? 'landscape' : 'portrait' },
      })
      .from(container)
      .save();
    document.body.removeChild(container);
  } catch {
    // Fallback: open clean document print window where user can Save as PDF
    printCleanHtml(html);
  }
}
