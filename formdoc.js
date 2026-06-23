// Generates a printable Word (.docx) proposal form from saved form data.
// Supports Arabic (RTL) and English (LTR) output.
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, WidthType, BorderStyle, ShadingType,
  HeadingLevel, VerticalAlign
} from 'docx';

const BRAND = '2E5A9C';
const LIGHT = 'E8EEF7';

// Pick the value for the chosen language with fallback to the other language.
function pick(v, lang) {
  if (v == null) return '';
  if (typeof v === 'string') return v;
  const a = v.ar || '', e = v.en || '';
  return lang === 'ar' ? (a || e) : (e || a);
}

const L = {
  ar: {
    beneficiary: 'الجهة المستفيدة', intermediary: 'الوسيط الاستشاري', address: 'العنوان',
    phone: 'هاتف (واتس)', email: 'البريد الإلكتروني', projectName: 'اسم المشروع',
    duration: 'مدة المشروع', region: 'منطقة التنفيذ', type: 'نوع المشروع',
    totalBudget: 'موازنة المشروع الكلية ($)', requested: 'قيمة المساهمة المطلوبة',
    supervision: 'جهة الإشراف والتنفيذ', monitoring: 'الرقابة والتقييم',
    phase: 'المرحلة', activities: 'الأنشطة', timeframe: 'الإطار الزمني',
    timelineTitle: 'الخطة الزمنية لأنشطة المشروع', budgetTitle: 'تفصيل الموازنة المالية',
    item: 'البيان', count: 'العدد', unitCost: 'تكلفة الوحدة $', total: 'التكلفة الإجمالية $',
    sign: 'المصادقة', assignee: 'المكلف', date: 'التاريخ', stamp: 'الختم الرسمي والتوقيع'
  },
  en: {
    beneficiary: 'Beneficiary', intermediary: 'Consulting Intermediary', address: 'Address',
    phone: 'Phone (WhatsApp)', email: 'Email', projectName: 'Project Name',
    duration: 'Project Duration', region: 'Implementation Area', type: 'Project Type',
    totalBudget: 'Total Project Budget ($)', requested: 'Requested Contribution',
    supervision: 'Supervision & Implementation', monitoring: 'Monitoring & Evaluation',
    phase: 'Phase', activities: 'Activities', timeframe: 'Timeframe',
    timelineTitle: 'Project Timeline', budgetTitle: 'Budget Breakdown',
    item: 'Item', count: 'Qty', unitCost: 'Unit Cost $', total: 'Total $',
    sign: 'Authorization', assignee: 'Authorized By', date: 'Date', stamp: 'Official Stamp & Signature'
  }
};

export async function buildFormDoc(form, lang = 'ar') {
  form = form || {};
  const rtl = lang === 'ar';
  const t = L[lang] || L.ar;
  const align = rtl ? AlignmentType.RIGHT : AlignmentType.LEFT;

  const run = (text, opts = {}) => new TextRun({ text: String(text == null ? '' : text), rightToLeft: rtl, font: rtl ? 'Arial' : 'Calibri', ...opts });
  const para = (text, opts = {}) => new Paragraph({ bidirectional: rtl, alignment: opts.align || align, spacing: { after: opts.after == null ? 80 : opts.after, before: opts.before || 0 }, children: Array.isArray(text) ? text : [run(text, opts.run || {})], ...(opts.heading ? { heading: opts.heading } : {}) });

  const border = { style: BorderStyle.SINGLE, size: 4, color: 'AAB4C4' };
  const borders = { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border };

  const cell = (content, opts = {}) => new TableCell({
    borders,
    width: opts.width ? { size: opts.width, type: WidthType.DXA } : undefined,
    shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    columnSpan: opts.span || undefined,
    children: (Array.isArray(content) ? content : [content]).map(c =>
      new Paragraph({ bidirectional: rtl, alignment: opts.align || align, children: [run(c, { bold: !!opts.bold, color: opts.color })] }))
  });

  const CONTENT_W = 9360;
  const children = [];

  // Title
  if (pick(form.titleAr ? { ar: form.titleAr, en: form.titleEn } : form.title, lang)) {
    children.push(new Paragraph({
      bidirectional: rtl, alignment: AlignmentType.CENTER, spacing: { after: 200 },
      children: [run(pick(form.title || { ar: form.titleAr, en: form.titleEn }, lang), { bold: true, size: 30, color: BRAND })]
    }));
  }

  // Two-column info table helper
  const infoRow = (label, value) => new TableRow({ children: [
    cell(label, { width: 3000, fill: LIGHT, bold: true }),
    cell(value, { width: 6360 })
  ]});

  const info = form.info || {};
  const infoRows = [
    infoRow(t.beneficiary, pick(info.beneficiary, lang)),
    infoRow(t.intermediary, pick(info.intermediary, lang)),
    infoRow(t.address, pick(info.address, lang)),
    infoRow(t.phone, info.phone || ''),
    infoRow(t.email, info.email || ''),
    infoRow(t.projectName, pick(info.projectName, lang)),
    infoRow(t.duration, pick(info.duration, lang)),
    infoRow(t.region, pick(info.region, lang)),
    infoRow(t.supervision, pick(info.supervision, lang)),
    infoRow(t.monitoring, pick(info.monitoring, lang)),
    infoRow(t.totalBudget, info.totalBudget || ''),
    infoRow(t.requested, pick(info.requested, lang))
  ];
  // Project types as a checklist line
  if (Array.isArray(info.types) && info.types.length) {
    const typeLine = info.types.map(x => `${x.checked ? '☑' : '☐'} ${pick(x, lang)}`).join('    ');
    infoRows.push(infoRow(t.type, typeLine));
  }
  children.push(new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [3000, 6360], rows: infoRows }));
  children.push(para('', { after: 120 }));

  // Narrative sections
  (form.sections || []).forEach(s => {
    const label = lang === 'ar' ? (s.labelAr || s.labelEn || '') : (s.labelEn || s.labelAr || '');
    const val = lang === 'ar' ? (s.ar || s.en || '') : (s.en || s.ar || '');
    if (!label && !val) return;
    children.push(new Table({
      width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
      rows: [
        new TableRow({ children: [cell(label, { fill: BRAND, bold: true, color: 'FFFFFF', width: CONTENT_W })] }),
        new TableRow({ children: [cell((val || '').split('\n'), { width: CONTENT_W })] })
      ]
    }));
    children.push(para('', { after: 100 }));
  });

  // Standard table builder
  const makeTable = (title, headerCells, dataRows, colWidths) => {
    if (title) children.push(new Paragraph({ bidirectional: rtl, alignment: align, spacing: { before: 120, after: 80 }, children: [run(title, { bold: true, size: 26, color: BRAND })] }));
    const rows = [new TableRow({ tableHeader: true, children: headerCells.map((h, i) => cell(h, { fill: BRAND, bold: true, color: 'FFFFFF', width: colWidths[i], align: AlignmentType.CENTER })) })];
    dataRows.forEach(r => rows.push(new TableRow({ children: r.map((c, i) => cell(c, { width: colWidths[i] })) })));
    children.push(new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: colWidths, rows }));
    children.push(para('', { after: 120 }));
  };

  // Timeline
  const tl = form.timeline || {};
  if (Array.isArray(tl.rows) && tl.rows.length) {
    const order = rtl ? [t.timeframe, t.activities, t.phase] : [t.phase, t.activities, t.timeframe];
    const widths = rtl ? [2200, 4960, 2200] : [2200, 4960, 2200];
    const data = tl.rows.map(r => {
      const phase = pick(r.phase, lang), act = pick(r.activities, lang), tf = pick(r.timeframe, lang);
      return rtl ? [tf, act, phase] : [phase, act, tf];
    });
    makeTable(t.timelineTitle, order, data, widths);
  }

  // Budget
  const bd = form.budget || {};
  if (Array.isArray(bd.rows) && bd.rows.length) {
    const headers = [t.item, t.count, t.unitCost, t.total];
    const widths = [4560, 1400, 1900, 1500];
    const data = bd.rows.map(r => [pick(r.item, lang), r.count || '', pick(r.unitCost, lang), r.total || '']);
    makeTable(t.budgetTitle, headers, data, widths);
    if (bd.totalValue || pick(bd.totalLabel, lang)) {
      children.push(new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [4560, 4800], rows: [
        new TableRow({ children: [cell(pick(bd.totalLabel, lang) || (rtl ? 'الإجمالي' : 'Total'), { fill: LIGHT, bold: true, width: 4560 }), cell(bd.totalValue || '', { bold: true, width: 4800 })] })
      ]}));
      children.push(para('', { after: 120 }));
    }
  }

  // Custom tables
  (form.customTables || []).forEach(ct => {
    const title = lang === 'ar' ? (ct.titleAr || ct.titleEn) : (ct.titleEn || ct.titleAr);
    const cols = (ct.columns || []).map(c => pick(c, lang));
    if (!cols.length) return;
    const w = Math.floor(CONTENT_W / cols.length);
    const widths = cols.map(() => w);
    const data = (ct.rows || []).map(row => cols.map((_, i) => pick(row[i], lang)));
    makeTable(title, cols, data, widths);
  });

  // Signature
  if (form.signature) {
    children.push(new Paragraph({ bidirectional: rtl, alignment: align, spacing: { before: 160, after: 80 }, children: [run(t.sign, { bold: true, size: 26, color: BRAND })] }));
    children.push(new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [2340, 2340, 2340, 2340], rows: [
      new TableRow({ children: [cell(t.assignee, { fill: LIGHT, bold: true, width: 2340 }), cell('', { width: 2340 }), cell(t.stamp, { fill: LIGHT, bold: true, width: 2340 }), cell('', { width: 2340 })] }),
      new TableRow({ children: [cell(t.date, { fill: LIGHT, bold: true, width: 2340 }), cell('', { width: 2340 }), cell('', { width: 2340 }), cell('', { width: 2340 })] })
    ]}));
  }

  // Header (org name lines) and footer
  const headerChildren = (form.headerLines || []).map(line =>
    new Paragraph({ bidirectional: rtl, alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: [run(pick(line, lang), { bold: true, size: 20, color: BRAND })] }));
  if (headerChildren.length) headerChildren.push(new Paragraph({ alignment: AlignmentType.CENTER, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BRAND, space: 1 } }, children: [] }));

  const footerChildren = (form.footerLines || []).map(line =>
    new Paragraph({ bidirectional: rtl, alignment: AlignmentType.CENTER, spacing: { before: 20 }, children: [run(pick(line, lang), { size: 16, color: '666666' })] }));

  const doc = new Document({
    styles: { default: { document: { run: { font: rtl ? 'Arial' : 'Calibri', size: 22 } } } },
    sections: [{
      properties: {
        page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } },
        ...(rtl ? { bidi: true } : {})
      },
      headers: headerChildren.length ? { default: new Header({ children: headerChildren }) } : undefined,
      footers: footerChildren.length ? { default: new Footer({ children: footerChildren }) } : undefined,
      children
    }]
  });

  return Packer.toBuffer(doc);
}
