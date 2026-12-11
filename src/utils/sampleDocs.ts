import { Document as DocxDocument, Packer, Paragraph, TextRun, AlignmentType, HeadingLevel } from 'docx';
import { PDFDocument } from 'pdf-lib';
import { SavedSignature, StoredDocument } from '../types/document';

function renderBilingualContractPage1(): string {
  const canvas = document.createElement('canvas');
  canvas.width = 1190;
  canvas.height = 1684;
  const ctx = canvas.getContext('2d')!;

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  // Subtle top accent bar
  ctx.fillStyle = '#1A56DB';
  ctx.fillRect(0, 0, canvas.width, 16);

  // Header
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 38px Cairo, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillText('عقد تقديم خدمات استشارية وتقنية', 1100, 120);

  ctx.fillStyle = '#475569';
  ctx.font = '600 22px system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.direction = 'ltr';
  ctx.fillText('CONSULTING & TECHNICAL SERVICES AGREEMENT', 90, 120);

  // Divider
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(90, 155);
  ctx.lineTo(1100, 155);
  ctx.stroke();

  // Contract metadata row
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(90, 185, 1010, 90);
  ctx.strokeStyle = '#E2E8F0';
  ctx.strokeRect(90, 185, 1010, 90);

  ctx.fillStyle = '#1E293B';
  ctx.font = 'bold 22px Cairo, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillText('رقم العقد: MST-2026-048   |   تاريخ التحرير: 06 ديسمبر 2026', 1070, 238);

  // Arabic Clause 1
  ctx.fillStyle = '#1A56DB';
  ctx.font = 'bold 26px Cairo, Arial, sans-serif';
  ctx.fillText('أولاً: أطراف العقد ونطاق العمل', 1100, 345);

  ctx.fillStyle = '#1E293B';
  ctx.font = '22px Cairo, Arial, sans-serif';
  const arLines = [
    'أُبرم هذا العقد بين شركة الأفق الرقمي للحلول التقنية (الطرف الأول) ومؤسسة الابتكار',
    'للخدمات المؤسسية (الطرف الثاني)، وذلك لتقديم خدمات التحول الرقمي وأرشفة',
    'المستندات وتطوير الأنظمة السحابية وفقاً للمعايير المتفق عليها في الملحق الفني.',
  ];
  arLines.forEach((line, idx) => {
    ctx.fillText(line, 1100, 395 + idx * 42);
  });

  // English Clause 1
  ctx.textAlign = 'left';
  ctx.direction = 'ltr';
  ctx.fillStyle = '#1A56DB';
  ctx.font = 'bold 22px system-ui, sans-serif';
  ctx.fillText('1. PARTIES & SCOPE OF WORK', 90, 565);

  ctx.fillStyle = '#334155';
  ctx.font = '19px system-ui, sans-serif';
  const enLines = [
    'This Agreement is entered into between Al-Ufuq Digital Solutions (First Party) and',
    'Innovation Enterprise Services (Second Party) for digital transformation, document',
    'archiving workflows, and secure electronic signature integration.',
  ];
  enLines.forEach((line, idx) => {
    ctx.fillText(line, 90, 608 + idx * 34);
  });

  // Clause 2 Arabic
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#1A56DB';
  ctx.font = 'bold 26px Cairo, Arial, sans-serif';
  ctx.fillText('ثانياً: المدة الزمنية والمقابل المالي', 1100, 770);

  ctx.fillStyle = '#1E293B';
  ctx.font = '22px Cairo, Arial, sans-serif';
  const arLines2 = [
    'يمتد العمل بهذا العقد لمدة اثني عشر (12) شهراً ميلادياً تبدأ من تاريخ التوقيع،',
    'وتُستحق الدفعات المالية على أربع مراحل ربع سنوية بناءً على تقارير الإنجاز المعتمدة.',
    'يلتزم الطرفان بالسرية التامة لجميع البيانات والوثائق المتبادلة إلكترونياً.',
  ];
  arLines2.forEach((line, idx) => {
    ctx.fillText(line, 1100, 820 + idx * 42);
  });

  // Financial table
  ctx.fillStyle = '#EFF6FF';
  ctx.fillRect(90, 990, 1010, 54);
  ctx.strokeStyle = '#BFDBFE';
  ctx.strokeRect(90, 990, 1010, 210);
  ctx.fillStyle = '#1E3A8A';
  ctx.font = 'bold 21px Cairo, Arial, sans-serif';
  ctx.fillText('المرحلة / Milestone', 1070, 1025);
  ctx.textAlign = 'left';
  ctx.direction = 'ltr';
  ctx.fillText('Amount (USD)', 120, 1025);

  const rows = [
    ['المرحلة الأولى: تحليل النظم والبنية', '$4,500.00'],
    ['المرحلة الثانية: بناء منصة الأرشفة والتوقيع', '$6,200.00'],
    ['المرحلة الثالثة: الاختبار والتدريب والتسليم', '$3,300.00'],
  ];
  rows.forEach((row, i) => {
    const y = 1085 + i * 48;
    ctx.strokeStyle = '#E2E8F0';
    ctx.beginPath();
    ctx.moveTo(90, y - 32);
    ctx.lineTo(1100, y - 32);
    ctx.stroke();

    ctx.textAlign = 'right';
    ctx.direction = 'rtl';
    ctx.fillStyle = '#1E293B';
    ctx.font = '20px Cairo, Arial, sans-serif';
    ctx.fillText(row[0], 1070, y);

    ctx.textAlign = 'left';
    ctx.direction = 'ltr';
    ctx.font = '600 20px monospace';
    ctx.fillText(row[1], 120, y);
  });

  // Signature area hint
  ctx.strokeStyle = '#94A3B8';
  ctx.setLineDash([8, 6]);
  ctx.strokeRect(90, 1300, 440, 190);
  ctx.strokeRect(660, 1300, 440, 190);
  ctx.setLineDash([]);

  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#475569';
  ctx.font = 'bold 20px Cairo, Arial, sans-serif';
  ctx.fillText('توقيع وختم الطرف الأول:', 1070, 1340);
  ctx.fillText('توقيع وختم الطرف الثاني:', 500, 1340);

  ctx.fillStyle = '#94A3B8';
  ctx.font = '17px Cairo, Arial, sans-serif';
  ctx.fillText('(اسحب التوقيع الإلكتروني هنا)', 1070, 1460);
  ctx.fillText('(اسحب التوقيع الإلكتروني هنا)', 500, 1460);

  // Footer
  ctx.fillStyle = '#64748B';
  ctx.font = '16px Cairo, Arial, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText('صفحة 1 من 2  ·  نموذج عقد رسمي جاهز للتوقيع الرقمي', canvas.width / 2, 1615);

  return canvas.toDataURL('image/jpeg', 0.92);
}

function renderBilingualContractPage2(): string {
  const canvas = document.createElement('canvas');
  canvas.width = 1190;
  canvas.height = 1684;
  const ctx = canvas.getContext('2d')!;

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  ctx.fillStyle = '#1A56DB';
  ctx.fillRect(0, 0, canvas.width, 16);

  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#1A56DB';
  ctx.font = 'bold 28px Cairo, Arial, sans-serif';
  ctx.fillText('ثالثاً: الأحكام العامة وحماية البيانات', 1100, 120);

  ctx.fillStyle = '#1E293B';
  ctx.font = '22px Cairo, Arial, sans-serif';
  const arClause3 = [
    '1. تُعد جميع التوقيعات الإلكترونية والأختام الموثقة على هذا المستند ملزمة قانونياً',
    '   لكلا الطرفين وفقاً للأنظمة المعمول بها في التعاملات الرقمية.',
    '2. يلتزم الطرف الأول بتسليم كافة الشيفرات المصدرية والوثائق التقنية عند إتمام',
    '   المرحلة الثالثة وسداد كامل المستحقات المالية.',
    '3. في حال نشوء أي خلاف حول تفسير بنود هذا العقد، يُحل ودياً خلال خمسة عشر',
    '   يوماً، وإلا يُحال إلى الجهات التحكيمية المختصة.',
  ];
  arClause3.forEach((line, i) => {
    ctx.fillText(line, 1100, 185 + i * 48);
  });

  ctx.textAlign = 'left';
  ctx.direction = 'ltr';
  ctx.fillStyle = '#1A56DB';
  ctx.font = 'bold 22px system-ui, sans-serif';
  ctx.fillText('3. GENERAL PROVISIONS & DATA PROTECTION', 90, 520);

  ctx.fillStyle = '#334155';
  ctx.font = '19px system-ui, sans-serif';
  const enClause3 = [
    'All electronic signatures and stamps affixed to this document carry full legal',
    'validity between the signing parties. Confidentiality obligations survive the',
    'termination of this Agreement for a period of three (3) years.',
  ];
  enClause3.forEach((line, i) => {
    ctx.fillText(line, 90, 568 + i * 36);
  });

  ctx.fillStyle = '#F1F5F9';
  ctx.fillRect(90, 740, 1010, 160);
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 22px Cairo, Arial, sans-serif';
  ctx.fillText('إقرار المراجعة والاعتماد النهائي', 1070, 795);
  ctx.font = '20px Cairo, Arial, sans-serif';
  ctx.fillStyle = '#475569';
  ctx.fillText('يُقر الموقعون أدناه بقراءة كافة بنود هذا العقد والموافقة عليها دون تحفظ.', 1070, 845);

  ctx.fillStyle = '#64748B';
  ctx.font = '16px Cairo, Arial, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText('صفحة 2 من 2  ·  نموذج عقد رسمي جاهز للتوقيع الرقمي', canvas.width / 2, 1615);

  return canvas.toDataURL('image/jpeg', 0.92);
}

function renderScannedInvoicePage(): string {
  const canvas = document.createElement('canvas');
  canvas.width = 1190;
  canvas.height = 1684;
  const ctx = canvas.getContext('2d')!;

  // Warm paper tint like a real document scan
  ctx.fillStyle = '#FAF8F5';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  // Subtle border frame
  ctx.strokeStyle = '#D6D3CD';
  ctx.lineWidth = 4;
  ctx.strokeRect(65, 65, 1060, 1554);

  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#1C1917';
  ctx.font = 'bold 36px Cairo, Arial, sans-serif';
  ctx.fillText('إيصال استلام وفاتورة خدمات رقمية', 1070, 150);

  ctx.fillStyle = '#57534E';
  ctx.font = '22px Cairo, Arial, sans-serif';
  ctx.fillText('رقم المرجع: INV-90214   ·   النسخة الممسوحة ضوئياً', 1070, 200);

  ctx.strokeStyle = '#A8A29E';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(100, 235);
  ctx.lineTo(1090, 235);
  ctx.stroke();

  const items = [
    ['أرشفة وتدقيق ملفات العقود السنوية (420 صفحة)', '1,850 ر.س'],
    ['معالجة وتحويل الأرشيف الورقي إلى صيغة PDF', '950 ر.س'],
    ['اعتماد التوقيع والختم الرقمي الموثق', '400 ر.س'],
  ];

  items.forEach((item, idx) => {
    const y = 320 + idx * 72;
    ctx.textAlign = 'right';
    ctx.direction = 'rtl';
    ctx.fillStyle = '#292524';
    ctx.font = '23px Cairo, Arial, sans-serif';
    ctx.fillText(item[0], 1070, y);

    ctx.textAlign = 'left';
    ctx.direction = 'ltr';
    ctx.font = 'bold 23px monospace';
    ctx.fillText(item[1], 120, y);
  });

  ctx.fillStyle = '#E7E5E4';
  ctx.fillRect(100, 560, 990, 76);
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#1C1917';
  ctx.font = 'bold 26px Cairo, Arial, sans-serif';
  ctx.fillText('الإجمالي المستحق', 1070, 608);
  ctx.textAlign = 'left';
  ctx.direction = 'ltr';
  ctx.fillText('3,200.00 SAR', 125, 608);

  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.fillStyle = '#78716C';
  ctx.font = '20px Cairo, Arial, sans-serif';
  ctx.fillText('ملاحظة: يمكن تدوير أو توقيع هذه النسخة الممسوحة أو تحويلها مباشرة إلى صور عالية الدقة.', 1070, 720);

  return canvas.toDataURL('image/jpeg', 0.88);
}

async function dataUrlToPdfBytes(imageUrls: string[]): Promise<ArrayBuffer> {
  const pdfDoc = await PDFDocument.create();
  for (const url of imageUrls) {
    const res = await fetch(url);
    const bytes = await res.arrayBuffer();
    const img = await pdfDoc.embedJpg(bytes);
    const page = pdfDoc.addPage([595.28, 841.89]); // A4 points
    page.drawImage(img, {
      x: 0,
      y: 0,
      width: 595.28,
      height: 841.89,
    });
  }
  const saved = await pdfDoc.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

function createDefaultStampDataUrl(): string {
  const canvas = document.createElement('canvas');
  canvas.width = 360;
  canvas.height = 180;
  const ctx = canvas.getContext('2d')!;
  ctx.clearRect(0, 0, 360, 180);

  ctx.strokeStyle = '#1D4ED8';
  ctx.lineWidth = 6;
  ctx.beginPath();
  ctx.roundRect(12, 12, 336, 156, 20);
  ctx.stroke();

  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.roundRect(22, 22, 316, 136, 14);
  ctx.stroke();

  ctx.fillStyle = '#1D4ED8';
  ctx.font = 'bold 30px Cairo, Arial, sans-serif';
  ctx.textAlign = 'center';
  ctx.direction = 'rtl';
  ctx.fillText('معتمد · نسخة رسمية', 180, 86);

  ctx.font = '600 18px system-ui, sans-serif';
  ctx.fillText('VERIFIED DIGITAL STAMP', 180, 126);

  return canvas.toDataURL('image/png');
}

export async function createInitialSamples(): Promise<{
  documents: StoredDocument[];
  signatures: SavedSignature[];
}> {
  const now = Date.now();

  // 1. Sample Bilingual Contract PDF
  const p1 = renderBilingualContractPage1();
  const p2 = renderBilingualContractPage2();
  const contractBytes = await dataUrlToPdfBytes([p1, p2]);
  const contractPlain = [
    'عقد تقديم خدمات استشارية وتقنية',
    'CONSULTING & TECHNICAL SERVICES AGREEMENT',
    'رقم العقد: MST-2026-048 | تاريخ التحرير: 06 ديسمبر 2026',
    'أولاً: أطراف العقد ونطاق العمل',
    'أُبرم هذا العقد بين شركة الأفق الرقمي للحلول التقنية ومؤسسة الابتكار للخدمات المؤسسية لتقديم خدمات التحول الرقمي وأرشفة المستندات.',
    'ثانياً: المدة الزمنية والمقابل المالي',
    'يمتد العمل لمدة 12 شهراً بإجمالي 14,000 دولار أمريكي على ثلاث مراحل.',
    'ثالثاً: الأحكام العامة وحماية البيانات',
    'تُعد جميع التوقيعات الإلكترونية ملزمة قانونياً لكلا الطرفين.',
  ].join('\n\n');

  const contractDoc: StoredDocument = {
    id: 'sample-contract-pdf',
    name: 'عقد خدمات استشارية - ثنائي اللغة.pdf',
    format: 'pdf',
    size: contractBytes.byteLength,
    createdAt: now - 3600_000 * 3,
    updatedAt: now - 3600_000 * 3,
    pageCount: 2,
    binaryData: contractBytes,
    plainText: contractPlain,
  };

  // 2. Sample Word (.docx) NDA Document
  const ndaHtml = `
    <h1 dir="rtl">اتفاقية عدم إفصاح وحماية سرية المعلومات (NDA)</h1>
    <p dir="rtl">حُررت هذه الاتفاقية بتاريخ <strong>06 ديسمبر 2026</strong> بين الطرفين الموقعين أدناه للحفاظ على سرية البيانات والمستندات التقنية والتجارية المتبادلة.</p>
    <h2 dir="rtl">البند الأول: تعريف المعلومات السرية</h2>
    <p dir="rtl">تشمل المعلومات السرية كافة الخطط، التصاميم، العقود، البيانات المالية، والملفات الرقمية التي يتم تسليمها إلكترونياً أو ورقياً.</p>
    <h2 dir="rtl">البند الثاني: التزامات الطرف المستلم</h2>
    <ul dir="rtl">
      <li>عدم نسخ أو نشر أو مشاركة أي مستند سري مع أطراف خارجية دون إذن خطي مسبق.</li>
      <li>استخدام التوقيع الإلكتروني المعتمد لتوثيق كافة المراسلات الرسمية.</li>
      <li>إتلاف أو إرجاع النسخ المؤقتة فور انتهاء الغرض من المشروع.</li>
    </ul>
    <p dir="ltr"><strong>English Summary:</strong> Both parties agree to maintain strict confidentiality of all exchanged digital and printed records for a term of three (3) years.</p>
  `.trim();

  const ndaPlain = [
    'اتفاقية عدم إفصاح وحماية سرية المعلومات (NDA)',
    'حُررت هذه الاتفاقية بتاريخ 06 ديسمبر 2026 بين الطرفين الموقعين أدناه للحفاظ على سرية البيانات والمستندات التقنية والتجارية المتبادلة.',
    'البند الأول: تعريف المعلومات السرية',
    'تشمل المعلومات السرية كافة الخطط، التصاميم، العقود، البيانات المالية، والملفات الرقمية.',
    'البند الثاني: التزامات الطرف المستلم',
    '- عدم نسخ أو نشر أي مستند سري دون إذن خطي مسبق.',
    '- استخدام التوقيع الإلكتروني المعتمد لتوثيق المراسلات.',
    'English Summary: Both parties agree to maintain strict confidentiality of all exchanged records.',
  ].join('\n\n');

  const docxInstance = new DocxDocument({
    sections: [
      {
        children: [
          new Paragraph({
            text: 'اتفاقية عدم إفصاح وحماية سرية المعلومات (NDA)',
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
            children: [
              new TextRun({
                text: 'حُررت هذه الاتفاقية بتاريخ 06 ديسمبر 2026 بين الطرفين الموقعين أدناه للحفاظ على سرية البيانات والمستندات التقنية والتجارية المتبادلة.',
              }),
            ],
          }),
          new Paragraph({
            text: 'البند الأول: تعريف المعلومات السرية',
            heading: HeadingLevel.HEADING_2,
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
            children: [
              new TextRun({
                text: 'تشمل المعلومات السرية كافة الخطط، التصاميم، العقود، البيانات المالية، والملفات الرقمية التي يتم تسليمها إلكترونياً أو ورقياً.',
              }),
            ],
          }),
          new Paragraph({
            text: 'البند الثاني: التزامات الطرف المستلم',
            heading: HeadingLevel.HEADING_2,
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
            children: [
              new TextRun({
                text: '1. عدم مشاركة أي مستند سري مع أطراف خارجية دون إذن خطي مسبق.\n2. استخدام التوقيع الإلكتروني المعتمد لتوثيق المراسلات الرسمية.',
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [
              new TextRun({
                text: 'English Summary: Both parties agree to maintain strict confidentiality of all exchanged records for 3 years.',
              }),
            ],
          }),
        ],
      },
    ],
  });

  const docxBlob = await Packer.toBlob(docxInstance);
  const docxBuffer = await docxBlob.arrayBuffer();

  const wordDoc: StoredDocument = {
    id: 'sample-nda-docx',
    name: 'اتفاقية عدم إفصاح (NDA).docx',
    format: 'docx',
    size: docxBuffer.byteLength,
    createdAt: now - 3600_000 * 2,
    updatedAt: now - 3600_000 * 2,
    pageCount: 1,
    binaryData: docxBuffer,
    htmlContent: ndaHtml,
    plainText: ndaPlain,
  };

  // 3. Sample Scanned Receipt PDF
  const scanUrl = renderScannedInvoicePage();
  const scanBytes = await dataUrlToPdfBytes([scanUrl]);
  const scannedDoc: StoredDocument = {
    id: 'sample-scanned-invoice',
    name: 'فاتورة خدمات ممسوحة ضوئياً.pdf',
    format: 'pdf',
    size: scanBytes.byteLength,
    createdAt: now - 3600_000,
    updatedAt: now - 3600_000,
    isScanned: true,
    pageCount: 1,
    binaryData: scanBytes,
    plainText: 'إيصال استلام وفاتورة خدمات رقمية\nرقم المرجع: INV-90214\nالإجمالي المستحق: 3,200.00 SAR',
  };

  const sampleStamp: SavedSignature = {
    id: 'sample-stamp-official',
    name: 'ختم اعتماد رسمي',
    kind: 'stamp',
    dataUrl: createDefaultStampDataUrl(),
    createdAt: now,
  };

  return {
    documents: [scannedDoc, wordDoc, contractDoc],
    signatures: [sampleStamp],
  };
}
