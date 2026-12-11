import { PDFDocument } from 'pdf-lib';
import { renderAsync } from 'docx-preview';
import { DocumentFormat, PlacedAnnotation, StoredDocument } from '../types/document';
import {
  extractPdfText,
  flattenAnnotationsToPdf,
  imagesToPdfBuffer,
  renderPdfPages,
} from './pdfEngine';
import {
  htmlToDocxBuffer,
  htmlToLegacyDocBuffer,
  htmlToPlainText,
  htmlToRtfString,
  injectAnnotationsIntoDocxBuffer,
  parseDocxBuffer,
  parseLegacyDocBuffer,
  rtfToPlainAndHtml,
} from './wordEngine';

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function wrapHtmlDocument(bodyHtml: string, title = 'مستند'): string {
  return `<!doctype html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(title)}</title>
<style>
  body { font-family: "Cairo", system-ui, sans-serif; max-width: 780px; margin: 40px auto; padding: 0 24px; line-height: 1.8; color: #0f172a; }
  h1, h2, h3 { color: #1e3a8a; }
  p, li { font-size: 16px; }
  table { width: 100%; border-collapse: collapse; margin: 16px 0; }
  td, th { border: 1px solid #cbd5e1; padding: 8px 12px; }
</style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

export async function renderHtmlToPdfBuffer(
  html: string,
  title = 'مستند',
  annotations: PlacedAnnotation[] = []
): Promise<ArrayBuffer> {
  const dom = new DOMParser().parseFromString(html, 'text/html');
  const topNodes = Array.from(dom.body.children);

  type TableCellSpec = { text: string; bg?: string; widthPct?: number; isHeader?: boolean };
  type BlockItem =
    | { kind: 'break' }
    | { kind: 'image'; src: string }
    | { kind: 'table'; rows: TableCellSpec[][] }
    | {
        kind: 'text';
        tag: string;
        text: string;
        align: 'right' | 'center' | 'left';
        dir: 'rtl' | 'ltr';
        fontFamily: string;
        color: string;
        bold: boolean;
        italic: boolean;
      };

  const blocks: BlockItem[] = [];

  const pushElement = (el: Element, prefix = '') => {
    const htmlEl = el as HTMLElement;
    if (htmlEl.classList?.contains('doc-page-break')) {
      blocks.push({ kind: 'break' });
      return;
    }
    if (el.tagName === 'IMG') {
      const src = el.getAttribute('src') || '';
      if (src) blocks.push({ kind: 'image', src });
      return;
    }
    if (el.tagName === 'TABLE') {
      const rows: TableCellSpec[][] = Array.from(el.querySelectorAll('tr')).map((tr) =>
        Array.from(tr.children)
          .filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
          .map((c) => {
            const cEl = c as HTMLElement;
            const wStr = cEl.style?.width || cEl.getAttribute('width') || '';
            const pctM = wStr.match(/(\d+(?:\.\d+)?)\s*%/);
            return {
              text: c.textContent?.trim() || '',
              bg: cEl.style?.backgroundColor || (c.tagName === 'TH' ? '#EFF6FF' : undefined),
              widthPct: pctM ? Number(pctM[1]) : undefined,
              isHeader: c.tagName === 'TH',
            };
          })
      );
      if (rows.length > 0) blocks.push({ kind: 'table', rows });
      return;
    }
    if (el.tagName === 'UL' || el.tagName === 'OL') {
      Array.from(el.querySelectorAll('li')).forEach((li, idx) =>
        pushElement(li, el.tagName === 'OL' ? `${idx + 1}. ` : '• ')
      );
      return;
    }

    const nestedImgs = Array.from(el.querySelectorAll('img'));
    const txt = (prefix + (el.textContent || '')).trim();
    if (txt) {
      const isAr = /[\u0600-\u06FF]/.test(txt);
      const dirAttr = el.getAttribute('dir');
      const dir: 'rtl' | 'ltr' =
        dirAttr === 'ltr' ? 'ltr' : dirAttr === 'rtl' ? 'rtl' : isAr ? 'rtl' : 'ltr';
      const styleAlign = htmlEl.style?.textAlign;
      const align: 'right' | 'center' | 'left' =
        styleAlign === 'center'
          ? 'center'
          : styleAlign === 'left'
          ? 'left'
          : styleAlign === 'right'
          ? 'right'
          : dir === 'rtl'
          ? 'right'
          : 'left';

      const styledSpan = el.querySelector(
        '[style*="font-family"],[style*="color"]'
      ) as HTMLElement | null;
      const fontFamily =
        htmlEl.style?.fontFamily || styledSpan?.style?.fontFamily || 'Cairo, Arial, sans-serif';
      const color =
        htmlEl.style?.color ||
        styledSpan?.style?.color ||
        (el.tagName === 'H1' ? '#1E3A8A' : el.tagName === 'H2' ? '#1A56DB' : '#1E293B');

      blocks.push({
        kind: 'text',
        tag: el.tagName,
        text: txt,
        align,
        dir,
        fontFamily,
        color,
        bold:
          el.tagName === 'H1' ||
          el.tagName === 'H2' ||
          el.tagName === 'H3' ||
          !!el.querySelector('b,strong'),
        italic: !!el.querySelector('i,em'),
      });
    }

    for (const imgEl of nestedImgs) {
      const src = imgEl.getAttribute('src') || '';
      if (src) blocks.push({ kind: 'image', src });
    }
  };

  if (topNodes.length > 0) {
    topNodes.forEach((n) => pushElement(n));
  } else {
    (dom.body.textContent || title)
      .split(/\n+/)
      .map((t) => t.trim())
      .filter(Boolean)
      .forEach((t) => {
        const isAr = /[\u0600-\u06FF]/.test(t);
        blocks.push({
          kind: 'text',
          tag: 'P',
          text: t,
          align: isAr ? 'right' : 'left',
          dir: isAr ? 'rtl' : 'ltr',
          fontFamily: 'Cairo, Arial, sans-serif',
          color: '#1E293B',
          bold: false,
          italic: false,
        });
      });
  }

  if (blocks.length === 0) {
    blocks.push({
      kind: 'text',
      tag: 'H1',
      text: title,
      align: 'right',
      dir: 'rtl',
      fontFamily: 'Cairo, Arial, sans-serif',
      color: '#1E3A8A',
      bold: true,
      italic: false,
    });
  }

  const pageW = 1190;
  const pageH = 1684;
  const marginX = 95;
  const maxWidth = pageW - marginX * 2;
  const pages: string[] = [];

  let canvas = document.createElement('canvas');
  canvas.width = pageW;
  canvas.height = pageH;
  let ctx = canvas.getContext('2d')!;
  const startNewPage = () => {
    canvas = document.createElement('canvas');
    canvas.width = pageW;
    canvas.height = pageH;
    ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, pageW, pageH);
    ctx.fillStyle = '#1A56DB';
    ctx.fillRect(0, 0, pageW, 10);
  };
  startNewPage();
  let y = 110;

  const flushPage = () => {
    pages.push(canvas.toDataURL('image/jpeg', 0.92));
    startNewPage();
    y = 110;
  };

  const measureAndWrap = (text: string, font: string, widthLimit: number): string[] => {
    ctx.font = font;
    const words = text.split(/\s+/);
    const lines: string[] = [];
    let current = '';
    for (const word of words) {
      const test = current ? `${current} ${word}` : word;
      if (ctx.measureText(test).width > widthLimit && current) {
        lines.push(current);
        current = word;
      } else {
        current = test;
      }
    }
    if (current) lines.push(current);
    return lines;
  };

  for (const block of blocks) {
    if (block.kind === 'break') {
      flushPage();
      continue;
    }

    if (block.kind === 'image') {
      try {
        const imgEl = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = reject;
          el.src = block.src;
        });
        const natW = imgEl.naturalWidth || 600;
        const natH = imgEl.naturalHeight || 400;
        const availW = maxWidth;
        const availH = pageH - 210;
        const scale = Math.min(availW / natW, availH / natH, 1.5);
        const drawW = Math.round(natW * scale);
        const drawH = Math.round(natH * scale);
        if (y + drawH > pageH - 95) flushPage();
        const drawX = Math.round((pageW - drawW) / 2);
        ctx.drawImage(imgEl, drawX, y - 20, drawW, drawH);
        y += drawH + 16;
      } catch {
        // Ignore unloaded inline images
      }
      continue;
    }

    if (block.kind === 'table') {
      const cols = Math.max(1, ...block.rows.map((r) => r.length));
      const rowH = 54;
      for (let rIdx = 0; rIdx < block.rows.length; rIdx++) {
        if (y + rowH > pageH - 95) flushPage();
        const row = block.rows[rIdx];
        const sumPct = row.reduce((s, c) => s + (c.widthPct || 0), 0);
        let curRightX = pageW - marginX;
        for (let cIdx = 0; cIdx < cols; cIdx++) {
          const cellSpec = row[cIdx];
          const colW =
            sumPct > 0 && cellSpec?.widthPct
              ? (cellSpec.widthPct / sumPct) * maxWidth
              : maxWidth / cols;
          const cellX = curRightX - colW;
          curRightX -= colW;
          if (cellSpec?.bg && cellSpec.bg !== 'transparent') {
            ctx.fillStyle = cellSpec.bg;
            ctx.fillRect(cellX, y - 34, colW, rowH);
          }
          ctx.strokeStyle = '#CBD5E1';
          ctx.lineWidth = 1.5;
          ctx.strokeRect(cellX, y - 34, colW, rowH);

          const cellText = cellSpec?.text || '';
          const isArCell = /[\u0600-\u06FF]/.test(cellText);
          ctx.font = `${cellSpec?.isHeader ? 'bold ' : ''}18px Cairo, Arial, sans-serif`;
          ctx.fillStyle = '#0F172A';
          ctx.textAlign = isArCell ? 'right' : 'left';
          ctx.direction = isArCell ? 'rtl' : 'ltr';
          ctx.fillText(cellText, isArCell ? cellX + colW - 14 : cellX + 14, y, Math.max(20, colW - 28));
        }
        y += rowH;
      }
      y += 16;
      continue;
    }

    const isH1 = block.tag === 'H1';
    const isH2 = block.tag === 'H2' || block.tag === 'H3';
    const fontSize = isH1 ? 34 : isH2 ? 27 : 22;
    const lineHeight = isH1 ? 48 : isH2 ? 40 : 36;
    const fontPrefix = `${block.italic ? 'italic ' : ''}${block.bold ? 'bold ' : ''}`;
    const font = `${fontPrefix}${fontSize}px ${block.fontFamily}`;
    const wrapped = measureAndWrap(block.text, font, maxWidth);

    for (const line of wrapped) {
      if (y + lineHeight > pageH - 95) flushPage();
      ctx.font = font;
      ctx.fillStyle = block.color;
      ctx.textAlign = block.align;
      ctx.direction = block.dir;
      const drawX =
        block.align === 'center'
          ? pageW / 2
          : block.align === 'right'
          ? pageW - marginX
          : marginX;
      ctx.fillText(line, drawX, y);
      y += lineHeight;
    }
    y += isH1 ? 18 : 12;
  }

  pages.push(canvas.toDataURL('image/jpeg', 0.92));

  const pdfDoc = await PDFDocument.create();
  for (const dataUrl of pages) {
    const imgBytes = await (await fetch(dataUrl)).arrayBuffer();
    const img = await pdfDoc.embedJpg(imgBytes);
    const page = pdfDoc.addPage([595.28, 841.89]);
    page.drawImage(img, { x: 0, y: 0, width: 595.28, height: 841.89 });
  }
  const saved = await pdfDoc.save();
  const baseBuffer = saved.buffer.slice(
    saved.byteOffset,
    saved.byteOffset + saved.byteLength
  ) as ArrayBuffer;

  if (annotations.length > 0) {
    return flattenAnnotationsToPdf(baseBuffer, annotations);
  }
  return baseBuffer;
}

export async function renderWordTemplateToPdfBuffer(
  docxTemplateBuffer: ArrayBuffer | undefined,
  fallbackHtml: string,
  title = 'مستند',
  annotations: PlacedAnnotation[] = [],
  sessionId?: string
): Promise<ArrayBuffer> {
  if (docxTemplateBuffer && docxTemplateBuffer.byteLength > 0) {
    const scratch = document.createElement('div');
    const styleHost = document.createElement('div');
    scratch.style.position = 'fixed';
    scratch.style.left = '-99999px';
    scratch.style.top = '0';
    scratch.style.visibility = 'hidden';
    scratch.style.pointerEvents = 'none';
    scratch.dir = 'ltr';
    document.body.appendChild(styleHost);
    document.body.appendChild(scratch);

    try {
      const cleanBuf = await injectAnnotationsIntoDocxBuffer(docxTemplateBuffer, [], sessionId);
      await renderAsync(cleanBuf, scratch, styleHost, {
        inWrapper: false,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        useBase64URL: true,
        className: 'mostanadati-docx',
      });

      const sections = Array.from(scratch.querySelectorAll('section')) as HTMLElement[];
      if (sections.length > 0) {
        const cssText = Array.from(styleHost.querySelectorAll('style'))
          .map((s) => s.textContent || '')
          .join('\n');

        const pdfDoc = await PDFDocument.create();
        let allPagesDrawn = true;

        for (const sec of sections) {
          const rect = sec.getBoundingClientRect();
          const w = Math.max(400, Math.round(rect.width || sec.offsetWidth || 794));
          const h = Math.max(500, Math.round(rect.height || sec.offsetHeight || 1123));
          const clone = sec.cloneNode(true) as HTMLElement;
          clone.style.margin = '0';
          clone.style.boxShadow = 'none';
          clone.style.background = '#FFFFFF';
          clone.setAttribute('xmlns', 'http://www.w3.org/1999/xhtml');

          const xhtml = new XMLSerializer().serializeToString(clone);
          const safeCss = cssText.replace(/\]\]>/g, '');
          const svg =
            `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}">` +
            `<style><![CDATA[${safeCss}]]></style>` +
            `<foreignObject x="0" y="0" width="100%" height="100%">${xhtml}</foreignObject>` +
            `</svg>`;
          const svgUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;

          const img = await new Promise<HTMLImageElement>((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = reject;
            el.src = svgUrl;
          });

          const scale = 1.65;
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(w * scale);
          canvas.height = Math.round(h * scale);
          const ctx = canvas.getContext('2d')!;
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

          // Verify canvas wasn't tainted and actually drew content
          const probe = ctx.getImageData(
            0,
            0,
            Math.min(canvas.width, 600),
            Math.min(canvas.height, 800)
          ).data;
          let hasNonWhite = false;
          for (let i = 0; i < probe.length; i += 64) {
            if (probe[i] < 248 || probe[i + 1] < 248 || probe[i + 2] < 248) {
              hasNonWhite = true;
              break;
            }
          }
          if (!hasNonWhite && (sec.textContent || '').trim().length > 0) {
            allPagesDrawn = false;
            break;
          }

          const jpgUrl = canvas.toDataURL('image/jpeg', 0.92);
          const jpgBytes = await (await fetch(jpgUrl)).arrayBuffer();
          const jpgImg = await pdfDoc.embedJpg(jpgBytes);
          const ptW = 595.28;
          const ptH = Math.max(400, (h / w) * ptW);
          const page = pdfDoc.addPage([ptW, ptH]);
          page.drawImage(jpgImg, { x: 0, y: 0, width: ptW, height: ptH });
        }

        if (allPagesDrawn && pdfDoc.getPageCount() > 0) {
          const saved = await pdfDoc.save();
          const baseBuf = saved.buffer.slice(
            saved.byteOffset,
            saved.byteOffset + saved.byteLength
          ) as ArrayBuffer;
          return annotations.length > 0
            ? flattenAnnotationsToPdf(baseBuf, annotations)
            : baseBuf;
        }
      }
    } catch {
      // Fallback to rich HTML-to-PDF renderer below
    } finally {
      scratch.remove();
      styleHost.remove();
    }
  }

  return renderHtmlToPdfBuffer(fallbackHtml, title, annotations);
}

export async function getDocumentHtmlAndText(
  doc: StoredDocument
): Promise<{ html: string; text: string; templateDocxBuffer?: ArrayBuffer }> {
  if (doc.htmlContent && doc.htmlContent.trim().length > 0) {
    if (
      doc.format === 'doc' &&
      !doc.templateDocxData &&
      (doc.originalBinaryData || doc.binaryData)?.byteLength
    ) {
      const reparsed = await parseLegacyDocBuffer(doc.originalBinaryData || doc.binaryData);
      const preferReparsed =
        reparsed.html.includes('<table') && !doc.htmlContent.includes('<table');
      return {
        html: preferReparsed ? reparsed.html : doc.htmlContent,
        text: reparsed.text || doc.plainText || htmlToPlainText(doc.htmlContent),
        templateDocxBuffer: reparsed.templateDocxBuffer,
      };
    }
    return {
      html: doc.htmlContent,
      text: doc.plainText || htmlToPlainText(doc.htmlContent),
      templateDocxBuffer: doc.templateDocxData,
    };
  }
  if (doc.format === 'pdf') {
    const extracted = (await extractPdfText(doc.binaryData)) || doc.plainText || '';
    const lines = extracted.split(/\n+/).filter(Boolean);
    const html = lines.length
      ? lines
          .map((l) => `<p dir="${/[\u0600-\u06FF]/.test(l) ? 'rtl' : 'ltr'}">${escapeHtml(l)}</p>`)
          .join('')
      : `<p dir="rtl">${escapeHtml(doc.name)} (مستند PDF)</p>`;
    return { html, text: extracted || doc.name };
  }
  if (doc.format === 'docx') {
    return parseDocxBuffer(doc.binaryData);
  }
  if (doc.format === 'doc') {
    return parseLegacyDocBuffer(doc.originalBinaryData || doc.binaryData);
  }
  if (doc.format === 'rtf') {
    const raw = new TextDecoder('latin1').decode(doc.binaryData);
    return rtfToPlainAndHtml(raw);
  }
  if (doc.format === 'html') {
    const raw = new TextDecoder('utf-8').decode(doc.binaryData);
    const dom = new DOMParser().parseFromString(raw, 'text/html');
    return {
      html: dom.body?.innerHTML || raw,
      text: dom.body?.textContent?.trim() || '',
    };
  }
  // txt
  const txt = new TextDecoder('utf-8').decode(doc.binaryData);
  const html = txt
    .split(/\n+/)
    .filter(Boolean)
    .map((l) => `<p dir="${/[\u0600-\u06FF]/.test(l) ? 'rtl' : 'ltr'}">${escapeHtml(l)}</p>`)
    .join('');
  return { html: html || '<p dir="rtl"></p>', text: txt };
}

export async function convertDocumentToFormat(
  doc: StoredDocument,
  targetFormat: DocumentFormat
): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
  mimeType: string;
  htmlContent?: string;
  plainText?: string;
  templateDocxData?: ArrayBuffer;
}> {
  const baseName = doc.name.replace(/\.[^.]+$/, '');
  const parsed = await getDocumentHtmlAndText(doc);
  const { html, text } = parsed;
  const docxTemplate =
    doc.format === 'docx'
      ? doc.originalBinaryData || doc.binaryData
      : doc.templateDocxData || parsed.templateDocxBuffer;

  if (targetFormat === 'pdf') {
    if (doc.format === 'pdf') {
      return {
        buffer: doc.binaryData.slice(0),
        fileName: `${baseName}.pdf`,
        mimeType: 'application/pdf',
        plainText: text,
      };
    }
    const pdfBuf = await renderWordTemplateToPdfBuffer(
      docxTemplate,
      html,
      baseName,
      doc.annotations || [],
      doc.id
    );
    return {
      buffer: pdfBuf,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      plainText: text,
      htmlContent: html,
    };
  }

  if (targetFormat === 'docx') {
    const buf = docxTemplate
      ? await injectAnnotationsIntoDocxBuffer(docxTemplate, doc.annotations || [], doc.id)
      : await htmlToDocxBuffer(html, doc.annotations || [], doc.id);
    return {
      buffer: buf,
      fileName: `${baseName}.docx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      htmlContent: html,
      plainText: text,
      templateDocxData: buf.slice(0),
    };
  }

  if (targetFormat === 'doc') {
    const buf =
      doc.format === 'doc' && (!doc.annotations || doc.annotations.length === 0)
        ? (doc.originalBinaryData || doc.binaryData).slice(0)
        : await htmlToLegacyDocBuffer(html, doc.annotations || []);
    const nextTemplate = docxTemplate
      ? doc.annotations && doc.annotations.length > 0
        ? await injectAnnotationsIntoDocxBuffer(docxTemplate, doc.annotations, doc.id)
        : docxTemplate.slice(0)
      : undefined;
    return {
      buffer: buf,
      fileName: `${baseName}.doc`,
      mimeType: 'application/msword',
      htmlContent: html,
      plainText: text,
      templateDocxData: nextTemplate,
    };
  }

  if (targetFormat === 'rtf') {
    const rtf = htmlToRtfString(html);
    const bytes = new TextEncoder().encode(rtf);
    return {
      buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
      fileName: `${baseName}.rtf`,
      mimeType: 'application/rtf',
      htmlContent: html,
      plainText: text,
    };
  }

  if (targetFormat === 'html') {
    const fullHtml = wrapHtmlDocument(html, baseName);
    const bytes = new TextEncoder().encode(fullHtml);
    return {
      buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
      fileName: `${baseName}.html`,
      mimeType: 'text/html;charset=utf-8',
      htmlContent: html,
      plainText: text,
    };
  }

  // txt
  const plain = text || htmlToPlainText(html);
  const bytes = new TextEncoder().encode(plain);
  return {
    buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
    fileName: `${baseName}.txt`,
    mimeType: 'text/plain;charset=utf-8',
    htmlContent: html,
    plainText: plain,
  };
}

export async function exportPdfToImages(
  buffer: ArrayBuffer,
  imageType: 'png' | 'jpeg'
): Promise<Array<{ name: string; dataUrl: string }>> {
  const rendered = await renderPdfPages(buffer, 2.0);
  const ext = imageType === 'png' ? 'png' : 'jpg';
  const out: Array<{ name: string; dataUrl: string }> = [];

  for (const p of rendered.pages) {
    if (imageType === 'png') {
      out.push({ name: `page-${p.pageIndex + 1}.${ext}`, dataUrl: p.dataUrl });
    } else {
      const img = await new Promise<HTMLImageElement>((res) => {
        const el = new Image();
        el.onload = () => res(el);
        el.src = p.dataUrl;
      });
      const c = document.createElement('canvas');
      c.width = img.width;
      c.height = img.height;
      const ctx = c.getContext('2d')!;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(img, 0, 0);
      out.push({ name: `page-${p.pageIndex + 1}.jpg`, dataUrl: c.toDataURL('image/jpeg', 0.92) });
    }
  }
  return out;
}

export async function importUploadedFile(file: File): Promise<StoredDocument> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const id = `doc-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const now = Date.now();

  if (['png', 'jpg', 'jpeg', 'webp', 'bmp'].includes(ext)) {
    const dataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
    const pdfBuffer = await imagesToPdfBuffer([dataUrl]);
    const base = file.name.replace(/\.[^.]+$/, '');
    return {
      id,
      name: `${base}.pdf`,
      format: 'pdf',
      size: pdfBuffer.byteLength,
      createdAt: now,
      updatedAt: now,
      isScanned: true,
      pageCount: 1,
      binaryData: pdfBuffer,
    };
  }

  const buffer = await file.arrayBuffer();
  let format: DocumentFormat = 'txt';
  if (ext === 'pdf') format = 'pdf';
  else if (ext === 'docx') format = 'docx';
  else if (ext === 'doc') format = 'doc';
  else if (ext === 'rtf') format = 'rtf';
  else if (ext === 'html' || ext === 'htm') format = 'html';

  const baseDoc: StoredDocument = {
    id,
    name: file.name,
    format,
    size: buffer.byteLength,
    createdAt: now,
    updatedAt: now,
    binaryData: buffer,
    originalBinaryData: format === 'docx' || format === 'doc' ? buffer.slice(0) : undefined,
  };

  if (format === 'pdf') {
    const rendered = await renderPdfPages(buffer, 0.8);
    baseDoc.pageCount = rendered.pageCount;
    baseDoc.plainText = rendered.pages.map((p) => p.text).filter(Boolean).join('\n\n');
  } else {
    const parsed = await getDocumentHtmlAndText(baseDoc);
    baseDoc.htmlContent = parsed.html;
    baseDoc.plainText = parsed.text;
    baseDoc.templateDocxData = parsed.templateDocxBuffer;
    baseDoc.pageCount = 1;
  }

  return baseDoc;
}
