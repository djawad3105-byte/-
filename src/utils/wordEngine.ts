import mammoth from 'mammoth';
import CFB from 'cfb';
import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document as DocxDocument,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  Packer,
  PageBreak,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
} from 'docx';
import { PlacedAnnotation } from '../types/document';

export interface ParsedWordResult {
  html: string;
  text: string;
  templateDocxBuffer?: ArrayBuffer;
  headerHtml?: string;
  footerHtml?: string;
  isZippedDocx?: boolean;
}

function extractTextboxesFromDocumentXml(xmlText: string): string[] {
  try {
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    const boxes = Array.from(doc.getElementsByTagName('*')).filter(
      (el) => el.localName === 'txbxContent'
    );
    const lines: string[] = [];
    for (const box of boxes) {
      const paras = Array.from(box.getElementsByTagName('*')).filter(
        (el) => el.localName === 'p'
      );
      for (const p of paras) {
        const txt = Array.from(p.getElementsByTagName('*'))
          .filter((el) => el.localName === 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim();
        if (txt) lines.push(txt);
      }
    }
    return lines;
  } catch {
    return [];
  }
}

export async function parseDocxBuffer(buffer: ArrayBuffer): Promise<ParsedWordResult> {
  const copy = buffer.slice(0);
  const [htmlRes, textRes] = await Promise.all([
    mammoth.convertToHtml({ arrayBuffer: copy }),
    mammoth.extractRawText({ arrayBuffer: buffer.slice(0) }),
  ]);

  let rawHtml = htmlRes.value?.trim() || '';
  let plain = textRes.value?.trim() || '';

  // Extract text inside Word Text Boxes (<w:txbxContent>) which mammoth omits
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const docXmlFile = zip.file('word/document.xml');
    if (docXmlFile) {
      const xmlText = await docXmlFile.async('string');
      const boxLines = extractTextboxesFromDocumentXml(xmlText);
      const missingLines = boxLines.filter(
        (line) => line.length > 0 && !plain.includes(line)
      );
      if (missingLines.length > 0) {
        const extraHtml = missingLines
          .map((line) => {
            const isAr = /[\u0600-\u06FF]/.test(line);
            return `<p dir="${isAr ? 'rtl' : 'ltr'}">${escapeHtml(line)}</p>`;
          })
          .join('');
        rawHtml = rawHtml ? `${rawHtml}${extraHtml}` : extraHtml;
        plain = plain ? `${plain}\n\n${missingLines.join('\n')}` : missingLines.join('\n');
      }
    }
  } catch {
    // Ignore zip inspection failure on non-standard inputs
  }

  const wrappedHtml = rawHtml
    ? rawHtml
    : plain
        .split(/\n+/)
        .filter(Boolean)
        .map((line) => {
          const isAr = /[\u0600-\u06FF]/.test(line);
          return `<p dir="${isAr ? 'rtl' : 'ltr'}">${escapeHtml(line)}</p>`;
        })
        .join('');

  return {
    html: wrappedHtml || '<p dir="rtl">مستند فارغ</p>',
    text: plain,
  };
}

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function decodeWindows1256Byte(b: number): string {
  // Full Arabic Windows-1256 map for 0x80..0xFF
  const map: Record<number, string> = {
    0x80: '€', 0x81: 'پ', 0x82: '‚', 0x83: 'ƒ', 0x84: '„', 0x85: '…', 0x86: '†', 0x87: '‡',
    0x88: 'ˆ', 0x89: '‰', 0x8a: 'ٹ', 0x8b: '‹', 0x8c: 'Œ', 0x8d: 'چ', 0x8e: 'ژ', 0x8f: 'ڈ',
    0x90: 'گ', 0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '–', 0x97: '—',
    0x98: 'ک', 0x99: '™', 0x9a: 'ڑ', 0x9b: '›', 0x9c: 'œ', 0x9d: '\u200c', 0x9e: '\u200d', 0x9f: 'ں',
    0xa0: ' ', 0xa1: '،', 0xa2: '¢', 0xa3: '£', 0xa4: '¤', 0xa5: '¥', 0xa6: '¦', 0xa7: '§',
    0xa8: '¨', 0xa9: '©', 0xaa: 'ھ', 0xab: '«', 0xac: '،', 0xad: '-', 0xae: '®', 0xaf: '¯',
    0xb0: '°', 0xb1: '±', 0xb2: '²', 0xb3: '³', 0xb4: '´', 0xb5: 'µ', 0xb6: '¶', 0xb7: '·',
    0xb8: '¸', 0xb9: '¹', 0xba: '؛', 0xbb: '»', 0xbc: '¼', 0xbd: '½', 0xbe: '¾', 0xbf: '؟',
    0xc0: 'ہ', 0xc1: 'ء', 0xc2: 'آ', 0xc3: 'أ', 0xc4: 'ؤ', 0xc5: 'إ', 0xc6: 'ئ', 0xc7: 'ا',
    0xc8: 'ب', 0xc9: 'ة', 0xca: 'ت', 0xcb: 'ث', 0xcc: 'ج', 0xcd: 'ح', 0xce: 'خ', 0xcf: 'د',
    0xd0: 'ذ', 0xd1: 'ر', 0xd2: 'ز', 0xd3: 'س', 0xd4: 'ش', 0xd5: 'ص', 0xd6: 'ض', 0xd7: '×',
    0xd8: 'ط', 0xd9: 'ظ', 0xda: 'ع', 0xdb: 'غ', 0xdc: 'ـ', 0xdd: 'ف', 0xde: 'ق', 0xdf: 'ك',
    0xe0: 'à', 0xe1: 'ل', 0xe2: 'â', 0xe3: 'م', 0xe4: 'ن', 0xe5: 'ه', 0xe6: 'و', 0xe7: 'ç',
    0xe8: 'è', 0xe9: 'é', 0xea: 'ê', 0xeb: 'ë', 0xec: 'ى', 0xed: 'ي', 0xee: 'î', 0xef: 'ï',
    0xf0: 'ً', 0xf1: 'ٌ', 0xf2: 'ٍ', 0xf3: 'َ', 0xf4: 'ô', 0xf5: 'ُ', 0xf6: 'ِ', 0xf7: '÷',
    0xf8: 'ّ', 0xf9: 'ù', 0xfa: 'ْ', 0xfb: 'û', 0xfc: 'ü', 0xfd: '\u200e', 0xfe: '\u200f', 0xff: 'ے',
  };
  if (b >= 0x20 && b <= 0x7e) return String.fromCharCode(b);
  if (b === 0x0d || b === 0x0a) return '\n';
  if (b === 0x09) return ' ';
  return map[b] || '';
}

function decodeBytesWithCharset(bytes: Uint8Array, charset = 'utf-8'): string {
  const lower = charset.toLowerCase();
  if (lower.includes('1256')) {
    try {
      return new TextDecoder('windows-1256').decode(bytes);
    } catch {
      let out = '';
      for (let i = 0; i < bytes.length; i++) out += decodeWindows1256Byte(bytes[i]);
      return out;
    }
  }
  try {
    return new TextDecoder(lower || 'utf-8', { fatal: false }).decode(bytes);
  } catch {
    return new TextDecoder('utf-8').decode(bytes);
  }
}

function decodeQuotedPrintableBytes(raw: string): Uint8Array {
  const unfolded = raw.replace(/=\r?\n/g, '');
  const out: number[] = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (
      unfolded[i] === '=' &&
      i + 2 < unfolded.length &&
      /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))
    ) {
      out.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      out.push(unfolded.charCodeAt(i) & 0xff);
    }
  }
  return new Uint8Array(out);
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function extractReadableRunsFromWordStream(bytes: Uint8Array): string {
  const utf16Lines: string[] = [];
  let current = '';
  for (let i = 0; i + 1 < bytes.length; i += 2) {
    const code = bytes[i] | (bytes[i + 1] << 8);
    const isArabic = code >= 0x0600 && code <= 0x06ff;
    const isLatin =
      (code >= 0x0020 && code <= 0x007e) ||
      (code >= 0x00a0 && code <= 0x00ff);
    const isLineBreak = code === 0x000d || code === 0x000a || code === 0x0007;

    if (isArabic || isLatin) {
      current += String.fromCharCode(code);
    } else if (isLineBreak) {
      if (current.trim().length >= 3) utf16Lines.push(current.trim());
      current = '';
    } else {
      if (current.trim().length >= 8) utf16Lines.push(current.trim());
      current = '';
    }
  }
  if (current.trim().length >= 8) utf16Lines.push(current.trim());

  const ansiLines: string[] = [];
  let ansiCur = '';
  for (let i = 0; i < bytes.length; i++) {
    const ch = decodeWindows1256Byte(bytes[i]);
    if (ch && ch !== '\n') {
      ansiCur += ch;
    } else if (ch === '\n') {
      if (ansiCur.trim().length >= 6) ansiLines.push(ansiCur.trim());
      ansiCur = '';
    } else {
      if (ansiCur.trim().length >= 10) ansiLines.push(ansiCur.trim());
      ansiCur = '';
    }
  }
  if (ansiCur.trim().length >= 10) ansiLines.push(ansiCur.trim());

  const utf16Text = utf16Lines
    .filter((l) => !/^(Microsoft|Normal\.dot|Times New Roman|Calibri|Arial|Root Entry|WordDocument)$/i.test(l))
    .join('\n');

  const ansiText = ansiLines
    .filter((l) => /[a-zA-Z\u0600-\u06FF]{3,}/.test(l))
    .filter((l) => !/^(Microsoft|Normal\.dot|Times New Roman|Root Entry|WordDocument|MSWordDoc)$/i.test(l))
    .join('\n');

  if (utf16Text.length >= ansiText.length * 0.6 && utf16Text.trim().length > 0) {
    return utf16Text;
  }
  return ansiText || utf16Text;
}

/**
 * Rich RTF -> Semantic HTML + Header/Footer + Tables + Images parser
 */
export function rtfToPlainAndHtml(rtf: string): ParsedWordResult {
  interface RtfSpanStyle {
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    fsHalfPt: number;
    cf: number;
    highlight: number;
    fontIdx: number;
  }
  interface RtfState extends RtfSpanStyle {
    align: 'right' | 'left' | 'center' | 'justify' | '';
    dir: 'rtl' | 'ltr' | '';
    inTable: boolean;
    skipDest: boolean;
    dest: 'body' | 'header' | 'footer' | 'fonttbl' | 'colortbl' | 'pict' | 'skip';
  }
  interface RtfCellDef {
    rightTwips: number;
    bgColor?: string;
    hasBorder: boolean;
    hMerge?: 'first' | 'cont';
    vMerge?: 'first' | 'cont';
  }
  interface RtfCellContent {
    html: string;
    bgColor?: string;
    widthPct?: number;
    colSpan?: number;
    hasBorder: boolean;
  }

  const fontCharsets = new Map<number, number>();
  const fontNames = new Map<number, string>();
  const colorTable: string[] = ['']; // index 0 = auto

  const defaultState = (): RtfState => ({
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    fsHalfPt: 24,
    cf: 0,
    highlight: 0,
    fontIdx: 0,
    align: '',
    dir: '',
    inTable: false,
    skipDest: false,
    dest: 'body',
  });

  const stack: RtfState[] = [defaultState()];
  const cur = () => stack[stack.length - 1];

  // Buffers for collecting fonttbl / colortbl / pict hex
  let fontEntryIdx = -1;
  let fontEntryBuf = '';
  let colorR = 0;
  let colorG = 0;
  let colorB = 0;
  let colorHasRgb = false;

  let pictType: 'png' | 'jpeg' | '' = '';
  let pictHex = '';
  let pictGroupDepth = -1;
  let headerGroupDepth = -1;
  let footerGroupDepth = -1;

  // Paragraph & table assembly per destination
  interface DestCollector {
    blocks: Array<
      | { kind: 'html'; html: string }
      | { kind: 'row'; cells: RtfCellContent[]; rowCellsDef: RtfCellDef[] }
    >;
    runsHtml: string;
    curRowCells: RtfCellContent[];
    rowDefs: RtfCellDef[];
    curCellDef: Partial<RtfCellDef>;
    pendingText: string;
    pendingStyle: RtfSpanStyle | null;
  }

  const makeCollector = (): DestCollector => ({
    blocks: [],
    runsHtml: '',
    curRowCells: [],
    rowDefs: [],
    curCellDef: { hasBorder: true },
    pendingText: '',
    pendingStyle: null,
  });

  const collectors: Record<'body' | 'header' | 'footer', DestCollector> = {
    body: makeCollector(),
    header: makeCollector(),
    footer: makeCollector(),
  };

  const activeCollector = (): DestCollector => {
    const d = cur().dest;
    if (d === 'header') return collectors.header;
    if (d === 'footer') return collectors.footer;
    return collectors.body;
  };

  const stylesEqual = (a: RtfSpanStyle, b: RtfSpanStyle) =>
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.strike === b.strike &&
    a.fsHalfPt === b.fsHalfPt &&
    a.cf === b.cf &&
    a.highlight === b.highlight &&
    a.fontIdx === b.fontIdx;

  const flushRuns = (col: DestCollector) => {
    if (!col.pendingText) return;
    const st = col.pendingStyle || cur();
    let inner = escapeHtml(col.pendingText);
    const styles: string[] = [];
    if (st.cf > 0 && colorTable[st.cf]) styles.push(`color:${colorTable[st.cf]}`);
    if (st.highlight > 0 && colorTable[st.highlight]) {
      styles.push(`background-color:${colorTable[st.highlight]}`);
    }
    if (st.fsHalfPt && st.fsHalfPt !== 24) {
      const px = Math.max(11, Math.min(48, Math.round((st.fsHalfPt / 2) * 1.333)));
      styles.push(`font-size:${px}px`);
    }
    const fName = fontNames.get(st.fontIdx);
    if (fName) styles.push(`font-family:${escapeHtml(fName)}, sans-serif`);
    if (styles.length > 0) inner = `<span style="${styles.join(';')}">${inner}</span>`;
    if (st.bold) inner = `<strong>${inner}</strong>`;
    if (st.italic) inner = `<em>${inner}</em>`;
    if (st.underline) inner = `<u>${inner}</u>`;
    if (st.strike) inner = `<s>${inner}</s>`;
    col.runsHtml += inner;
    col.pendingText = '';
  };

  const appendChar = (ch: string) => {
    const st = cur();
    if (st.skipDest || st.dest === 'skip') return;
    if (st.dest === 'fonttbl') {
      fontEntryBuf += ch;
      return;
    }
    if (st.dest === 'colortbl') {
      if (ch === ';') {
        if (colorHasRgb) {
          const hex = `#${colorR.toString(16).padStart(2, '0')}${colorG
            .toString(16)
            .padStart(2, '0')}${colorB.toString(16).padStart(2, '0')}`.toUpperCase();
          colorTable.push(hex);
        } else if (colorTable.length > 0) {
          // leading ';' keeps index 0 empty, subsequent ';' push ''
          colorTable.push('');
        }
        colorR = 0;
        colorG = 0;
        colorB = 0;
        colorHasRgb = false;
      }
      return;
    }
    if (st.dest === 'pict') {
      if (/[0-9a-fA-F]/.test(ch)) pictHex += ch;
      return;
    }

    const col = activeCollector();
    const curStyle: RtfSpanStyle = {
      bold: st.bold,
      italic: st.italic,
      underline: st.underline,
      strike: st.strike,
      fsHalfPt: st.fsHalfPt,
      cf: st.cf,
      highlight: st.highlight,
      fontIdx: st.fontIdx,
    };
    if (col.pendingStyle && !stylesEqual(col.pendingStyle, curStyle)) {
      flushRuns(col);
    }
    col.pendingStyle = curStyle;
    col.pendingText += ch;
  };

  const finalizeParagraph = (col: DestCollector, st: RtfState, forceBreak = false) => {
    flushRuns(col);
    const content = col.runsHtml.trim();
    col.runsHtml = '';
    if (!content && !forceBreak) return;
    if (st.inTable) {
      // Inside a table cell, keep paragraph wrapped cleanly inside runsHtml?
      // Wait: if multiple paragraphs appear before \cell, wrap and re-accumulate!
      const dir = st.dir || (/[\u0600-\u06FF]/.test(content) ? 'rtl' : 'ltr');
      const align = st.align || (dir === 'rtl' ? 'right' : 'left');
      col.runsHtml = `<p dir="${dir}" style="text-align:${align};margin:2px 0;">${content}</p>`;
      return;
    }
    const plainCheck = content.replace(/<[^>]+>/g, '');
    const dir = st.dir || (/[\u0600-\u06FF]/.test(plainCheck) ? 'rtl' : 'ltr');
    const align = st.align || (dir === 'rtl' ? 'right' : 'left');
    const tag =
      st.fsHalfPt >= 34 && st.bold
        ? 'h1'
        : st.fsHalfPt >= 28 && st.bold
        ? 'h2'
        : 'p';
    col.blocks.push({
      kind: 'html',
      html: `<${tag} dir="${dir}" style="text-align:${align};">${content || '<br/>'}</${tag}>`,
    });
  };

  const finalizeCell = (col: DestCollector) => {
    flushRuns(col);
    const cellIdx = col.curRowCells.length;
    const def = col.rowDefs[cellIdx];
    const html = col.runsHtml.trim() || '&nbsp;';
    col.runsHtml = '';
    col.curRowCells.push({
      html,
      bgColor: def?.bgColor,
      hasBorder: def?.hasBorder ?? true,
    });
  };

  const finalizeRow = (col: DestCollector) => {
    if (col.pendingText || col.runsHtml) {
      finalizeCell(col);
    }
    if (col.curRowCells.length > 0) {
      col.blocks.push({
        kind: 'row',
        cells: col.curRowCells,
        rowCellsDef: [...col.rowDefs],
      });
    }
    col.curRowCells = [];
  };

  let i = 0;
  while (i < rtf.length) {
    const ch = rtf[i];
    if (ch === '{') {
      const parent = cur();
      stack.push({ ...parent });
      i++;
      continue;
    }
    if (ch === '}') {
      const depth = stack.length;
      const closing = cur();
      if (closing.dest === 'fonttbl' && fontEntryIdx >= 0 && fontEntryBuf.trim()) {
        const cleanFont = fontEntryBuf.replace(/;/g, '').trim();
        if (cleanFont) fontNames.set(fontEntryIdx, cleanFont);
        fontEntryIdx = -1;
        fontEntryBuf = '';
      }
      if (depth === pictGroupDepth && pictType && pictHex.length >= 32) {
        const byteCount = Math.floor(pictHex.length / 2);
        const imgBytes = new Uint8Array(byteCount);
        for (let k = 0; k < byteCount; k++) {
          imgBytes[k] = parseInt(pictHex.slice(k * 2, k * 2 + 2), 16) || 0;
        }
        const mime = pictType === 'png' ? 'image/png' : 'image/jpeg';
        const dataUrl = `data:${mime};base64,${bytesToBase64(imgBytes)}`;
        stack.pop();
        const col = activeCollector();
        flushRuns(col);
        col.runsHtml += `<img src="${dataUrl}" alt="صورة المستند" style="max-width:100%;height:auto;" />`;
        pictType = '';
        pictHex = '';
        pictGroupDepth = -1;
        i++;
        continue;
      }
      if (depth === headerGroupDepth) {
        finalizeParagraph(collectors.header, closing);
        headerGroupDepth = -1;
      }
      if (depth === footerGroupDepth) {
        finalizeParagraph(collectors.footer, closing);
        footerGroupDepth = -1;
      }
      if (stack.length > 1) stack.pop();
      i++;
      continue;
    }

    if (ch === '\\') {
      i++;
      if (i >= rtf.length) break;
      const next = rtf[i];
      if (next === '\\' || next === '{' || next === '}') {
        appendChar(next);
        i++;
        continue;
      }
      if (next === '~') {
        appendChar(' ');
        i++;
        continue;
      }
      if (next === '-' || next === '_') {
        appendChar('-');
        i++;
        continue;
      }
      if (next === "'") {
        const hex = rtf.slice(i + 1, i + 3);
        const byte = parseInt(hex, 16);
        if (!Number.isNaN(byte)) {
          const cs = fontCharsets.get(cur().fontIdx) ?? 178;
          if (cs === 178 || byte >= 0xc0) {
            appendChar(decodeWindows1256Byte(byte));
          } else {
            appendChar(String.fromCharCode(byte));
          }
        }
        i += 3;
        continue;
      }
      if (next === '*') {
        // Ignore special destinations unless inside pict or known headers
        if (cur().dest !== 'pict' && cur().dest !== 'header' && cur().dest !== 'footer') {
          cur().skipDest = true;
          cur().dest = 'skip';
        }
        i++;
        continue;
      }

      let word = '';
      while (i < rtf.length && /[a-zA-Z]/.test(rtf[i])) {
        word += rtf[i];
        i++;
      }
      let paramStr = '';
      if (i < rtf.length && (rtf[i] === '-' || /\d/.test(rtf[i]))) {
        paramStr += rtf[i];
        i++;
        while (i < rtf.length && /\d/.test(rtf[i])) {
          paramStr += rtf[i];
          i++;
        }
      }
      if (rtf[i] === ' ') i++;
      const param = paramStr ? parseInt(paramStr, 10) : NaN;
      const st = cur();

      // Destination selectors
      if (word === 'fonttbl') {
        st.dest = 'fonttbl';
        continue;
      }
      if (word === 'colortbl') {
        st.dest = 'colortbl';
        continue;
      }
      if (word === 'stylesheet' || word === 'info' || word === 'object' || word === 'fldinst') {
        st.skipDest = true;
        st.dest = 'skip';
        continue;
      }
      if (word === 'pict') {
        st.dest = 'pict';
        pictType = '';
        pictHex = '';
        pictGroupDepth = stack.length;
        continue;
      }
      if (word === 'header' || word === 'headerl' || word === 'headerr' || word === 'headerf') {
        st.dest = 'header';
        st.skipDest = false;
        headerGroupDepth = stack.length;
        continue;
      }
      if (word === 'footer' || word === 'footerl' || word === 'footerr' || word === 'footerf') {
        st.dest = 'footer';
        st.skipDest = false;
        footerGroupDepth = stack.length;
        continue;
      }

      if (st.dest === 'fonttbl') {
        if (word === 'f' && !Number.isNaN(param)) {
          if (fontEntryIdx >= 0 && fontEntryBuf.trim()) {
            const cleanFont = fontEntryBuf.replace(/;/g, '').trim();
            if (cleanFont) fontNames.set(fontEntryIdx, cleanFont);
          }
          fontEntryIdx = param;
          fontEntryBuf = '';
        } else if (word === 'fcharset' && !Number.isNaN(param) && fontEntryIdx >= 0) {
          fontCharsets.set(fontEntryIdx, param);
        }
        continue;
      }
      if (st.dest === 'colortbl') {
        if (word === 'red' && !Number.isNaN(param)) {
          colorR = clampByte(param);
          colorHasRgb = true;
        } else if (word === 'green' && !Number.isNaN(param)) {
          colorG = clampByte(param);
          colorHasRgb = true;
        } else if (word === 'blue' && !Number.isNaN(param)) {
          colorB = clampByte(param);
          colorHasRgb = true;
        }
        continue;
      }
      if (st.dest === 'pict') {
        if (word === 'pngblip') pictType = 'png';
        else if (word === 'jpegblip') pictType = 'jpeg';
        else if (word === 'bin' && !Number.isNaN(param) && param > 0) {
          // Raw binary inside pict
          const slice = rtf.slice(i, i + param);
          for (let b = 0; b < slice.length; b++) {
            pictHex += (slice.charCodeAt(b) & 0xff).toString(16).padStart(2, '0');
          }
          i += param;
        }
        continue;
      }
      if (st.skipDest || st.dest === 'skip') continue;

      const col = activeCollector();
      switch (word) {
        case 'b':
          flushRuns(col);
          st.bold = param !== 0;
          break;
        case 'i':
          flushRuns(col);
          st.italic = param !== 0;
          break;
        case 'ul':
        case 'uldb':
        case 'ulth':
          flushRuns(col);
          st.underline = param !== 0;
          break;
        case 'ulnone':
        case 'ul0':
          flushRuns(col);
          st.underline = false;
          break;
        case 'strike':
        case 'striked':
          flushRuns(col);
          st.strike = param !== 0;
          break;
        case 'fs':
          if (!Number.isNaN(param) && param > 0) {
            flushRuns(col);
            st.fsHalfPt = param;
          }
          break;
        case 'cf':
          if (!Number.isNaN(param)) {
            flushRuns(col);
            st.cf = param;
          }
          break;
        case 'highlight':
        case 'cb':
          if (!Number.isNaN(param)) {
            flushRuns(col);
            st.highlight = param;
          }
          break;
        case 'f':
          if (!Number.isNaN(param)) {
            flushRuns(col);
            st.fontIdx = param;
          }
          break;
        case 'plain':
          flushRuns(col);
          st.bold = false;
          st.italic = false;
          st.underline = false;
          st.strike = false;
          st.fsHalfPt = 24;
          st.cf = 0;
          st.highlight = 0;
          break;
        case 'pard':
          st.align = '';
          st.dir = '';
          st.inTable = false;
          break;
        case 'qr':
          st.align = 'right';
          break;
        case 'ql':
          st.align = 'left';
          break;
        case 'qc':
          st.align = 'center';
          break;
        case 'qj':
          st.align = 'justify';
          break;
        case 'rtlpar':
          st.dir = 'rtl';
          break;
        case 'ltrpar':
          st.dir = 'ltr';
          break;
        case 'intbl':
          st.inTable = true;
          break;
        case 'trowd':
          col.rowDefs = [];
          col.curCellDef = { hasBorder: true };
          break;
        case 'clcbpat':
          if (!Number.isNaN(param) && colorTable[param]) {
            col.curCellDef.bgColor = colorTable[param];
          }
          break;
        case 'clmgf':
          col.curCellDef.hMerge = 'first';
          break;
        case 'clmrg':
          col.curCellDef.hMerge = 'cont';
          break;
        case 'clvmgf':
          col.curCellDef.vMerge = 'first';
          break;
        case 'clvmrg':
          col.curCellDef.vMerge = 'cont';
          break;
        case 'cellx':
          if (!Number.isNaN(param)) {
            col.rowDefs.push({
              rightTwips: param,
              bgColor: col.curCellDef.bgColor,
              hasBorder: col.curCellDef.hasBorder ?? true,
              hMerge: col.curCellDef.hMerge,
              vMerge: col.curCellDef.vMerge,
            });
            col.curCellDef = { hasBorder: true };
          }
          break;
        case 'cell':
          finalizeCell(col);
          break;
        case 'row':
          finalizeRow(col);
          break;
        case 'par':
          finalizeParagraph(col, st);
          break;
        case 'line':
          flushRuns(col);
          col.runsHtml += '<br/>';
          break;
        case 'tab':
          appendChar('  ');
          break;
        case 'page':
          finalizeParagraph(col, st, true);
          col.blocks.push({
            kind: 'html',
            html: '<div class="doc-page-break" style="border-top:2px dashed #cbd5e1;margin:20px 0;text-align:center;font-size:11px;color:#94a3b8;">——— فاصل صفحة ———</div>',
          });
          break;
        case 'u':
          if (!Number.isNaN(param)) {
            const code = param < 0 ? param + 65536 : param;
            appendChar(String.fromCharCode(code));
            if (rtf[i] === '?') i++;
          }
          break;
        default:
          break;
      }
      continue;
    }

    if (ch === '\r' || ch === '\n') {
      i++;
      continue;
    }
    appendChar(ch);
    i++;
  }

  // Flush any trailing content
  finalizeParagraph(collectors.body, cur());

  const renderCollectorHtml = (col: DestCollector): string => {
    const out: string[] = [];
    let tableRows: Array<{ cells: RtfCellContent[]; rowCellsDef: RtfCellDef[] }> = [];

    const flushTable = () => {
      if (tableRows.length === 0) return;
      const trs = tableRows
        .map((r) => {
          const defs = r.rowCellsDef;
          const totalW = defs.length > 0 ? Math.max(1, defs[defs.length - 1].rightTwips) : 0;
          const tds = r.cells
            .map((cell, cIdx) => {
              const prevRight = cIdx > 0 && defs[cIdx - 1] ? defs[cIdx - 1].rightTwips : 0;
              const curRight = defs[cIdx]?.rightTwips || 0;
              const pct =
                totalW > 0 && curRight > prevRight
                  ? Math.max(6, Math.round(((curRight - prevRight) / totalW) * 100))
                  : undefined;
              const styles: string[] = [
                cell.hasBorder ? 'border:1px solid #cbd5e1' : 'border:none',
                'padding:6px 10px',
                'vertical-align:top',
              ];
              if (pct) styles.push(`width:${pct}%`);
              if (cell.bgColor) styles.push(`background-color:${cell.bgColor}`);
              return `<td style="${styles.join(';')}">${cell.html}</td>`;
            })
            .join('');
          return `<tr>${tds}</tr>`;
        })
        .join('');
      out.push(
        `<table style="width:100%;border-collapse:collapse;margin:12px 0;"><tbody>${trs}</tbody></table>`
      );
      tableRows = [];
    };

    for (const blk of col.blocks) {
      if (blk.kind === 'row') {
        tableRows.push({ cells: blk.cells, rowCellsDef: blk.rowCellsDef });
      } else {
        flushTable();
        out.push(blk.html);
      }
    }
    flushTable();
    return out.join('');
  };

  const bodyHtml = renderCollectorHtml(collectors.body) || '<p dir="rtl">تم استيراد ملف RTF</p>';
  const headerHtml = renderCollectorHtml(collectors.header) || undefined;
  const footerHtml = renderCollectorHtml(collectors.footer) || undefined;
  const plain = htmlToPlainText(bodyHtml);

  return {
    html: bodyHtml,
    text: plain || 'تم استيراد ملف RTF',
    headerHtml,
    footerHtml,
  };
}

function clampByte(n: number): number {
  return n < 0 ? 0 : n > 255 ? 255 : n;
}

/**
 * Inlines simple CSS rules from <style> tags onto matching DOM elements so Word templates
 * exported as HTML or MHTML keep their table borders, backgrounds, colors, widths, and alignments.
 */
function inlineCssRulesIntoBody(doc: Document): void {
  const styles = Array.from(doc.querySelectorAll('style'))
    .map((s) => s.textContent || '')
    .join('\n');
  if (!styles.trim()) return;

  const cleanCss = styles
    .replace(/\/\*[\s\S]*?\*\//g, '')
    .replace(/@[a-zA-Z-]+[^{]*\{[^}]*\}/g, '');

  for (const ruleMatch of cleanCss.matchAll(/([^{}]+)\{([^}]*)\}/g)) {
    const selectorGroup = ruleMatch[1].trim();
    const decls = ruleMatch[2].trim();
    if (!selectorGroup || !decls) continue;

    for (const rawSel of selectorGroup.split(',')) {
      const sel = rawSel.trim();
      if (!sel || sel.includes(':') || sel.startsWith('@')) continue;
      try {
        const targets = Array.from(doc.body.querySelectorAll(sel)) as HTMLElement[];
        for (const el of targets) {
          const existing = el.getAttribute('style') || '';
          el.setAttribute('style', existing ? `${decls}; ${existing}` : decls);
        }
      } catch {
        // Ignore unsupported pseudo-selectors
      }
    }
  }
}

function parseMhtmlOrHtmlBytes(bytes: Uint8Array): ParsedWordResult {
  const rawAscii = new TextDecoder('latin1').decode(bytes.slice(0, 4096));
  const isMhtml =
    /MIME-Version:/i.test(rawAscii) ||
    /multipart\/related/i.test(rawAscii) ||
    /^From:\s/im.test(rawAscii);

  let htmlString = '';
  const assetMap = new Map<string, string>();

  if (isMhtml) {
    const fullLatin = new TextDecoder('latin1').decode(bytes);
    const boundaryMatch = fullLatin.match(/boundary="?([^"\r\n;]+)"?/i);
    const parts = boundaryMatch
      ? fullLatin.split(`--${boundaryMatch[1]}`).slice(1)
      : [fullLatin];

    for (const part of parts) {
      if (part.trim().startsWith('--')) continue;
      const splitIdx = part.search(/\r?\n\r?\n/);
      if (splitIdx === -1) continue;
      const headers = part.slice(0, splitIdx);
      const bodyRaw = part.slice(splitIdx).replace(/^\r?\n\r?\n/, '');
      const cType = (headers.match(/Content-Type:\s*([^\r\n;]+)/i)?.[1] || '').trim().toLowerCase();
      const charset = (headers.match(/charset="?([^"\r\n;]+)"?/i)?.[1] || 'utf-8').trim();
      const encoding = (headers.match(/Content-Transfer-Encoding:\s*([^\r\n]+)/i)?.[1] || '')
        .trim()
        .toLowerCase();
      const cLoc = (headers.match(/Content-Location:\s*([^\r\n]+)/i)?.[1] || '').trim();
      const cId = (headers.match(/Content-ID:\s*<?([^>\r\n]+)>?/i)?.[1] || '').trim();

      if (cType.includes('text/html') && !htmlString) {
        if (encoding === 'quoted-printable') {
          htmlString = decodeBytesWithCharset(decodeQuotedPrintableBytes(bodyRaw), charset);
        } else if (encoding === 'base64') {
          const binStr = atob(bodyRaw.replace(/\s+/g, ''));
          const bArr = Uint8Array.from(binStr, (c) => c.charCodeAt(0));
          htmlString = decodeBytesWithCharset(bArr, charset);
        } else {
          const bArr = Uint8Array.from(bodyRaw, (c) => c.charCodeAt(0) & 0xff);
          htmlString = decodeBytesWithCharset(bArr, charset);
        }
      } else if (cType.startsWith('image/')) {
        const cleanB64 =
          encoding === 'base64'
            ? bodyRaw.replace(/\s+/g, '')
            : bytesToBase64(decodeQuotedPrintableBytes(bodyRaw));
        const dataUrl = `data:${cType};base64,${cleanB64}`;
        if (cLoc) {
          assetMap.set(cLoc, dataUrl);
          const fileNameOnly = cLoc.split('/').pop();
          if (fileNameOnly) assetMap.set(fileNameOnly, dataUrl);
        }
        if (cId) assetMap.set(`cid:${cId}`, dataUrl);
      }
    }
  }

  if (!htmlString) {
    const charsetMatch = rawAscii.match(/charset=["']?([a-zA-Z0-9_-]+)/i);
    const declaredCharset = charsetMatch?.[1] || 'utf-8';
    htmlString = decodeBytesWithCharset(bytes, declaredCharset);
    // If UTF-8 produced replacement chars and no charset was declared, try Windows-1256
    if (!charsetMatch && htmlString.includes('\uFFFD')) {
      htmlString = decodeBytesWithCharset(bytes, 'windows-1256');
    }
  }

  const dom = new DOMParser().parseFromString(htmlString, 'text/html');
  // Strip Word conditional comments / script tags safely
  dom.querySelectorAll('script,noscript,xml,o\\:p').forEach((el) => el.remove());

  if (assetMap.size > 0) {
    dom.querySelectorAll('img').forEach((img) => {
      const src = img.getAttribute('src') || '';
      const mapped =
        assetMap.get(src) || assetMap.get(src.split('/').pop() || '');
      if (mapped) img.setAttribute('src', mapped);
    });
  }

  inlineCssRulesIntoBody(dom);
  const bodyHtml = dom.body?.innerHTML?.trim() || htmlString;
  const plain = htmlToPlainText(bodyHtml) || dom.body?.textContent?.trim() || '';
  return {
    html: bodyHtml || '<p dir="rtl">مستند فارغ</p>',
    text: plain,
  };
}

interface PapxFormatInfo {
  fcEnd: number;
  inTable: boolean;
  isTtp: boolean;
  align: 'left' | 'center' | 'right' | 'justify' | '';
  bidi: boolean | null;
  outLvl: number; // 0..2 => H1..H3, 9 => normal
  colWidthsPct: number[];
}

interface ChpxFormatInfo {
  fcStart: number;
  fcEnd: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSizeHalfPt?: number;
  colorHex?: string;
}

const WORD_ICO_PALETTE = [
  '', '#000000', '#0000FF', '#00FFFF', '#00FF00', '#FF00FF', '#FF0000', '#FFFF00',
  '#FFFFFF', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#C0C0C0',
];

function getSprmOperandSize(sprm: number, grpprl: Uint8Array, pos: number): number {
  const spra = (sprm >> 13) & 0x07;
  if (spra === 0 || spra === 1) return 1;
  if (spra === 2 || spra === 4 || spra === 5) return 2;
  if (spra === 3) return 4;
  if (spra === 7) return 3;
  // Variable length (spra === 6)
  if (sprm === 0xd608) {
    // sprmTDefTable uses 2-byte size minus 1
    if (pos + 2 > grpprl.length) return grpprl.length - pos;
    return (grpprl[pos] | (grpprl[pos + 1] << 8)) + 1;
  }
  if (pos >= grpprl.length) return 0;
  const len = grpprl[pos];
  return len === 255 && sprm === 0xc615 ? 2 : 1 + len;
}

function parsePapxGrpprl(grpprl: Uint8Array, fcEnd: number): PapxFormatInfo {
  const info: PapxFormatInfo = {
    fcEnd,
    inTable: false,
    isTtp: false,
    align: '',
    bidi: null,
    outLvl: 9,
    colWidthsPct: [],
  };

  let p = 0;
  while (p + 2 <= grpprl.length) {
    const sprm = grpprl[p] | (grpprl[p + 1] << 8);
    p += 2;
    const opSize = getSprmOperandSize(sprm, grpprl, p);
    if (p + opSize > grpprl.length) break;

    if (sprm === 0x2416) {
      info.inTable = grpprl[p] !== 0;
    } else if (sprm === 0x2417) {
      info.isTtp = grpprl[p] !== 0;
    } else if (sprm === 0x2403 || sprm === 0x2461) {
      const jc = grpprl[p];
      info.align = jc === 1 ? 'center' : jc === 2 ? 'right' : jc === 3 ? 'justify' : 'left';
    } else if (sprm === 0x2441) {
      info.bidi = grpprl[p] !== 0;
    } else if (sprm === 0x2640) {
      info.outLvl = grpprl[p];
    } else if (sprm === 0xd608 && opSize >= 5) {
      const itcMac = grpprl[p + 2];
      if (itcMac > 0 && itcMac <= 32 && p + 3 + (itcMac + 1) * 2 <= grpprl.length) {
        const dv = new DataView(grpprl.buffer, grpprl.byteOffset + p + 3, (itcMac + 1) * 2);
        const dxa: number[] = [];
        for (let k = 0; k <= itcMac; k++) dxa.push(dv.getInt16(k * 2, true));
        const total = Math.max(1, dxa[itcMac] - dxa[0]);
        for (let k = 0; k < itcMac; k++) {
          info.colWidthsPct.push(Math.max(5, Math.round(((dxa[k + 1] - dxa[k]) / total) * 100)));
        }
      }
    }
    p += opSize;
  }
  return info;
}

function parseChpxGrpprl(grpprl: Uint8Array, fcStart: number, fcEnd: number): ChpxFormatInfo {
  const info: ChpxFormatInfo = { fcStart, fcEnd };
  let p = 0;
  while (p + 2 <= grpprl.length) {
    const sprm = grpprl[p] | (grpprl[p + 1] << 8);
    p += 2;
    const opSize = getSprmOperandSize(sprm, grpprl, p);
    if (p + opSize > grpprl.length) break;

    if (sprm === 0x0835) info.bold = (grpprl[p] & 1) !== 0;
    else if (sprm === 0x0836) info.italic = (grpprl[p] & 1) !== 0;
    else if (sprm === 0x0837) info.strike = (grpprl[p] & 1) !== 0;
    else if (sprm === 0x2a3e) info.underline = grpprl[p] !== 0;
    else if (sprm === 0x4a43 && opSize >= 2) {
      const hps = grpprl[p] | (grpprl[p + 1] << 8);
      if (hps >= 12 && hps <= 160) info.fontSizeHalfPt = hps;
    } else if (sprm === 0x2a42) {
      const ico = grpprl[p];
      if (ico > 0 && WORD_ICO_PALETTE[ico]) info.colorHex = WORD_ICO_PALETTE[ico];
    } else if (sprm === 0x6870 && opSize >= 4) {
      const r = grpprl[p];
      const g = grpprl[p + 1];
      const b = grpprl[p + 2];
      if (grpprl[p + 3] !== 0xff) {
        info.colorHex = `#${r.toString(16).padStart(2, '0')}${g
          .toString(16)
          .padStart(2, '0')}${b.toString(16).padStart(2, '0')}`.toUpperCase();
      }
    }
    p += opSize;
  }
  return info;
}

function parsePlcfBtePapx(
  wordBytes: Uint8Array,
  tableBytes: Uint8Array,
  fcPlcf: number,
  lcbPlcf: number
): PapxFormatInfo[] {
  const out: PapxFormatInfo[] = [];
  if (!fcPlcf || lcbPlcf < 8 || fcPlcf + lcbPlcf > tableBytes.length) return out;
  const n = Math.floor((lcbPlcf - 4) / 8);
  const tv = new DataView(tableBytes.buffer, tableBytes.byteOffset + fcPlcf, lcbPlcf);
  for (let i = 0; i < n; i++) {
    const pn = tv.getUint32(4 * (n + 1) + i * 4, true) & 0x3fffff;
    const fkpOff = pn * 512;
    if (fkpOff + 512 > wordBytes.length) continue;
    const fkp = wordBytes.subarray(fkpOff, fkpOff + 512);
    const crun = fkp[511];
    if (!crun || crun > 100 || 4 * (crun + 1) >= 511) continue;
    const fv = new DataView(fkp.buffer, fkp.byteOffset, 512);
    for (let r = 0; r < crun; r++) {
      const fcEnd = fv.getUint32((r + 1) * 4, true);
      const bxOff = 4 * (crun + 1) + r * 13;
      if (bxOff >= 511) break;
      const bOffset = fkp[bxOff] * 2;
      if (bOffset === 0 || bOffset + 2 >= 511) continue;
      let cb = fkp[bOffset] * 2;
      let grpStart = bOffset + 1;
      if (cb === 0 && grpStart < 511) {
        cb = fkp[grpStart] * 2;
        grpStart += 1;
      }
      if (cb > 2 && grpStart + 2 < 511) {
        const end = Math.min(511, grpStart + cb);
        // First 2 bytes inside PAPX are istd (style index)
        out.push(parsePapxGrpprl(fkp.subarray(grpStart + 2, end), fcEnd));
      }
    }
  }
  out.sort((a, b) => a.fcEnd - b.fcEnd);
  return out;
}

function parsePlcfBteChpx(
  wordBytes: Uint8Array,
  tableBytes: Uint8Array,
  fcPlcf: number,
  lcbPlcf: number
): ChpxFormatInfo[] {
  const out: ChpxFormatInfo[] = [];
  if (!fcPlcf || lcbPlcf < 8 || fcPlcf + lcbPlcf > tableBytes.length) return out;
  const n = Math.floor((lcbPlcf - 4) / 8);
  const tv = new DataView(tableBytes.buffer, tableBytes.byteOffset + fcPlcf, lcbPlcf);
  for (let i = 0; i < n; i++) {
    const pn = tv.getUint32(4 * (n + 1) + i * 4, true) & 0x3fffff;
    const fkpOff = pn * 512;
    if (fkpOff + 512 > wordBytes.length) continue;
    const fkp = wordBytes.subarray(fkpOff, fkpOff + 512);
    const crun = fkp[511];
    if (!crun || crun > 120 || 4 * (crun + 1) >= 511) continue;
    const fv = new DataView(fkp.buffer, fkp.byteOffset, 512);
    for (let r = 0; r < crun; r++) {
      const fcStart = fv.getUint32(r * 4, true);
      const fcEnd = fv.getUint32((r + 1) * 4, true);
      const bOffset = fkp[4 * (crun + 1) + r] * 2;
      if (bOffset === 0 || bOffset + 1 >= 511) continue;
      const cb = fkp[bOffset];
      if (cb > 0 && bOffset + 1 + cb <= 511) {
        out.push(parseChpxGrpprl(fkp.subarray(bOffset + 1, bOffset + 1 + cb), fcStart, fcEnd));
      }
    }
  }
  out.sort((a, b) => a.fcStart - b.fcStart);
  return out;
}

function extractEmbeddedBlipImages(cfbContainer: CFB.CFB$Container): string[] {
  const urls: string[] = [];
  const streams = ['/Pictures', '/Data', '/WordDocument'];
  for (const name of streams) {
    const entry = CFB.find(cfbContainer, name);
    if (!entry?.content) continue;
    const buf = new Uint8Array(entry.content as Uint8Array);
    // Scan for PNG (\x89PNG\r\n\x1a\n ... IEND)
    for (let i = 0; i + 16 < buf.length && urls.length < 12; i++) {
      if (
        buf[i] === 0x89 &&
        buf[i + 1] === 0x50 &&
        buf[i + 2] === 0x4e &&
        buf[i + 3] === 0x47 &&
        buf[i + 4] === 0x0d &&
        buf[i + 5] === 0x0a &&
        buf[i + 6] === 0x1a &&
        buf[i + 7] === 0x0a
      ) {
        // Locate IEND chunk
        for (let j = i + 8; j + 12 <= buf.length && j - i < 4_000_000; j++) {
          if (
            buf[j] === 0x49 &&
            buf[j + 1] === 0x45 &&
            buf[j + 2] === 0x4e &&
            buf[j + 3] === 0x44
          ) {
            const end = Math.min(buf.length, j + 8);
            urls.push(`data:image/png;base64,${bytesToBase64(buf.subarray(i, end))}`);
            i = end;
            break;
          }
        }
      } else if (
        buf[i] === 0xff &&
        buf[i + 1] === 0xd8 &&
        buf[i + 2] === 0xff &&
        (buf[i + 3] === 0xe0 || buf[i + 3] === 0xe1 || buf[i + 3] === 0xdb)
      ) {
        // Scan for JPEG EOI (FF D9)
        for (let j = i + 4; j + 2 <= buf.length && j - i < 4_000_000; j++) {
          if (buf[j] === 0xff && buf[j + 1] === 0xd9) {
            const end = j + 2;
            if (end - i > 256) {
              urls.push(`data:image/jpeg;base64,${bytesToBase64(buf.subarray(i, end))}`);
            }
            i = end;
            break;
          }
        }
      }
    }
    if (urls.length > 0 && name !== '/WordDocument') break;
  }
  return urls;
}

function stripWordFieldCodes(chars: Array<{ ch: string; fc: number }>): Array<{ ch: string; fc: number }> {
  const out: Array<{ ch: string; fc: number }> = [];
  let fieldDepth = 0;
  const inResultStack: boolean[] = [];
  for (const item of chars) {
    const code = item.ch.charCodeAt(0);
    if (code === 0x13) {
      fieldDepth++;
      inResultStack.push(false);
    } else if (code === 0x14 && fieldDepth > 0) {
      inResultStack[inResultStack.length - 1] = true;
    } else if (code === 0x15 && fieldDepth > 0) {
      fieldDepth--;
      inResultStack.pop();
    } else if (fieldDepth === 0 || inResultStack[inResultStack.length - 1]) {
      out.push(item);
    }
  }
  return out;
}

export async function parseLegacyDocBuffer(buffer: ArrayBuffer): Promise<ParsedWordResult> {
  const bytes = new Uint8Array(buffer.slice(0));

  // Case 0: DOCX ZIP file renamed with .doc extension (PK\x03\x04)
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
    const docxParsed = await parseDocxBuffer(buffer);
    return {
      ...docxParsed,
      templateDocxBuffer: buffer.slice(0),
      isZippedDocx: true,
    };
  }

  const headAscii = new TextDecoder('latin1').decode(bytes.slice(0, 1024)).trimStart();

  // Case 1: RTF wrapped as .doc
  if (headAscii.startsWith('{\\rtf')) {
    const raw = new TextDecoder('latin1').decode(bytes);
    const parsedRtf = rtfToPlainAndHtml(raw);
    const templateDocxBuffer = await htmlToDocxBuffer(parsedRtf.html, [], undefined, {
      headerHtml: parsedRtf.headerHtml,
      footerHtml: parsedRtf.footerHtml,
    });
    return { ...parsedRtf, templateDocxBuffer };
  }

  // Case 2: HTML / MIME-HTML saved as .doc
  if (/<html|<!doctype|<head|<style|<xml|MIME-Version:|Content-Type:\s*multipart/i.test(headAscii)) {
    const parsedHtml = parseMhtmlOrHtmlBytes(bytes);
    const templateDocxBuffer = await htmlToDocxBuffer(parsedHtml.html);
    return { ...parsedHtml, templateDocxBuffer };
  }

  // Case 3: Genuine OLE2 Compound File Binary Format (.doc Word 97-2003)
  try {
    const cfbContainer = CFB.read(bytes, { type: 'array' });
    const wordEntry = CFB.find(cfbContainer, '/WordDocument');
    const streamBytes = wordEntry?.content
      ? new Uint8Array(wordEntry.content as Uint8Array)
      : bytes;

    const extractedImages = extractEmbeddedBlipImages(cfbContainer);
    const cpEntries: Array<{ ch: string; fc: number }> = [];
    let papxList: PapxFormatInfo[] = [];
    let chpxList: ChpxFormatInfo[] = [];
    let ccpText = 0;
    let ccpFtn = 0;
    let ccpHdd = 0;

    if (streamBytes.length > 512) {
      const dv = new DataView(streamBytes.buffer, streamBytes.byteOffset, streamBytes.byteLength);
      const wIdent = dv.getUint16(0, true);
      if (wIdent === 0xa5ec || wIdent === 0xa5dc) {
        ccpText = dv.getUint32(0x004c, true);
        ccpFtn = dv.getUint32(0x0050, true);
        ccpHdd = dv.getUint32(0x0054, true);

        const tableFlag = dv.getUint16(10, true);
        const tableName = (tableFlag & 0x0200) !== 0 ? '/1Table' : '/0Table';
        const tableEntry = CFB.find(cfbContainer, tableName);
        if (tableEntry?.content && streamBytes.length > 0x1aa) {
          const tableBytes = new Uint8Array(tableEntry.content as Uint8Array);

          const fcChpx = dv.getUint32(0x00fa, true);
          const lcbChpx = dv.getUint32(0x00fe, true);
          const fcPapx = dv.getUint32(0x0102, true);
          const lcbPapx = dv.getUint32(0x0106, true);
          papxList = parsePlcfBtePapx(streamBytes, tableBytes, fcPapx, lcbPapx);
          chpxList = parsePlcfBteChpx(streamBytes, tableBytes, fcChpx, lcbChpx);

          const fcClx = dv.getUint32(0x01a2, true);
          const lcbClx = dv.getUint32(0x01a6, true);
          if (fcClx > 0 && lcbClx > 4 && fcClx + lcbClx <= tableBytes.length) {
            const clx = tableBytes.slice(fcClx, fcClx + lcbClx);
            let pos = 0;
            while (pos < clx.length && clx[pos] === 1) {
              if (pos + 3 > clx.length) break;
              const cbGrpprl = clx[pos + 1] | (clx[pos + 2] << 8);
              pos += 3 + cbGrpprl;
            }
            if (pos + 5 < clx.length && clx[pos] === 2) {
              const pcdtView = new DataView(
                clx.buffer,
                clx.byteOffset + pos + 1,
                clx.length - pos - 1
              );
              const lcb = pcdtView.getUint32(0, true);
              const plcLen = Math.min(lcb, clx.length - pos - 5);
              if (plcLen >= 12) {
                const n = Math.floor((plcLen - 4) / 12);
                const cps: number[] = [];
                for (let k = 0; k <= n; k++) {
                  cps.push(pcdtView.getUint32(4 + k * 4, true));
                }
                const piecesOffset = 4 + (n + 1) * 4;
                for (let k = 0; k < n; k++) {
                  const charCount = cps[k + 1] - cps[k];
                  if (charCount <= 0 || charCount > 250000) continue;
                  const fcVal = pcdtView.getUint32(piecesOffset + k * 8 + 2, true);
                  const isAnsi = (fcVal & 0x40000000) !== 0;
                  const fcBase = isAnsi ? (fcVal & 0x3fffffff) / 2 : fcVal & 0x3fffffff;
                  if (isAnsi) {
                    for (let c = 0; c < charCount && fcBase + c < streamBytes.length; c++) {
                      const rawB = streamBytes[fcBase + c];
                      const ch =
                        rawB === 0x0d || rawB === 0x07 || rawB === 0x0b || rawB === 0x0c || rawB === 0x13 || rawB === 0x14 || rawB === 0x15
                          ? String.fromCharCode(rawB)
                          : decodeWindows1256Byte(rawB);
                      if (ch) cpEntries.push({ ch, fc: fcBase + c });
                    }
                  } else {
                    for (let c = 0; c < charCount && fcBase + c * 2 + 1 < streamBytes.length; c++) {
                      const code =
                        streamBytes[fcBase + c * 2] | (streamBytes[fcBase + c * 2 + 1] << 8);
                      if (code !== 0xffff) {
                        cpEntries.push({ ch: String.fromCharCode(code), fc: fcBase + c * 2 });
                      }
                    }
                  }
                }
              }
            }
          }
        }
      }
    }

    if (cpEntries.length > 0) {
      const lookupPapx = (fc: number): PapxFormatInfo | undefined => {
        for (let i = 0; i < papxList.length; i++) {
          if (fc <= papxList[i].fcEnd) return papxList[i];
        }
        return undefined;
      };
      const lookupChpx = (fc: number): ChpxFormatInfo | undefined => {
        for (let i = 0; i < chpxList.length; i++) {
          if (fc >= chpxList[i].fcStart && fc < chpxList[i].fcEnd) return chpxList[i];
        }
        return undefined;
      };

      const renderRunEntries = (entries: Array<{ ch: string; fc: number }>): string => {
        let html = '';
        let buf = '';
        let curKey = '';
        let curFmt: ChpxFormatInfo | undefined;

        const flushBuf = () => {
          if (!buf) return;
          let inner = escapeHtml(buf);
          const styles: string[] = [];
          if (curFmt?.colorHex) styles.push(`color:${curFmt.colorHex}`);
          if (curFmt?.fontSizeHalfPt && curFmt.fontSizeHalfPt !== 24) {
            const px = Math.max(11, Math.min(48, Math.round((curFmt.fontSizeHalfPt / 2) * 1.333)));
            styles.push(`font-size:${px}px`);
          }
          if (styles.length > 0) inner = `<span style="${styles.join(';')}">${inner}</span>`;
          if (curFmt?.bold) inner = `<strong>${inner}</strong>`;
          if (curFmt?.italic) inner = `<em>${inner}</em>`;
          if (curFmt?.underline) inner = `<u>${inner}</u>`;
          if (curFmt?.strike) inner = `<s>${inner}</s>`;
          html += inner;
          buf = '';
        };

        for (const item of entries) {
          const fmt = lookupChpx(item.fc);
          const key = fmt
            ? `${fmt.bold ? 1 : 0}${fmt.italic ? 1 : 0}${fmt.underline ? 1 : 0}${fmt.strike ? 1 : 0}:${fmt.fontSizeHalfPt || 24}:${fmt.colorHex || ''}`
            : 'plain';
          if (key !== curKey) {
            flushBuf();
            curKey = key;
            curFmt = fmt;
          }
          buf += item.ch;
        }
        flushBuf();
        return html;
      };

      const buildStoryHtml = (rawSlice: Array<{ ch: string; fc: number }>): string => {
        const cleaned = stripWordFieldCodes(rawSlice);
        type StoryItem =
          | { kind: 'p'; html: string; tag: string; dir: 'rtl' | 'ltr'; align: string }
          | { kind: 'break' }
          | { kind: 'cell'; html: string; dir: 'rtl' | 'ltr'; align: string; endFc: number }
          | { kind: 'rowEnd'; colWidthsPct: number[] };

        const items: StoryItem[] = [];
        let acc: Array<{ ch: string; fc: number }> = [];

        for (let k = 0; k < cleaned.length; k++) {
          const item = cleaned[k];
          const code = item.ch.charCodeAt(0);
          if (code === 0x0c) {
            if (acc.length > 0) {
              const pHtml = renderRunEntries(acc).trim();
              if (pHtml) {
                const isAr = /[\u0600-\u06FF]/.test(pHtml.replace(/<[^>]+>/g, ''));
                items.push({
                  kind: 'p',
                  html: pHtml,
                  tag: 'p',
                  dir: isAr ? 'rtl' : 'ltr',
                  align: isAr ? 'right' : 'left',
                });
              }
              acc = [];
            }
            items.push({ kind: 'break' });
            continue;
          }

          if (code === 0x07) {
            const papx = lookupPapx(item.fc);
            const cellHtml = renderRunEntries(acc).trim();
            acc = [];
            if (papx?.isTtp || (!cellHtml && items[items.length - 1]?.kind === 'cell')) {
              items.push({
                kind: 'rowEnd',
                colWidthsPct: papx?.colWidthsPct || [],
              });
            } else {
              const plain = cellHtml.replace(/<[^>]+>/g, '');
              const dir: 'rtl' | 'ltr' =
                papx?.bidi !== null && papx?.bidi !== undefined
                  ? papx.bidi
                    ? 'rtl'
                    : 'ltr'
                  : /[\u0600-\u06FF]/.test(plain)
                  ? 'rtl'
                  : 'ltr';
              const align = papx?.align || (dir === 'rtl' ? 'right' : 'left');
              items.push({ kind: 'cell', html: cellHtml || '&nbsp;', dir, align, endFc: item.fc });
            }
            continue;
          }

          if (code === 0x0d || code === 0x0a) {
            const papx = lookupPapx(item.fc);
            const pHtml = renderRunEntries(acc).trim();
            acc = [];
            if (!pHtml) continue;
            const plain = pHtml.replace(/<[^>]+>/g, '');
            const dir: 'rtl' | 'ltr' =
              papx?.bidi !== null && papx?.bidi !== undefined
                ? papx.bidi
                  ? 'rtl'
                  : 'ltr'
                : /[\u0600-\u06FF]/.test(plain)
                ? 'rtl'
                : 'ltr';
            const align = papx?.align || (dir === 'rtl' ? 'right' : 'left');
            const tag =
              papx?.outLvl === 0 ? 'h1' : papx?.outLvl === 1 ? 'h2' : papx?.outLvl === 2 ? 'h3' : 'p';
            items.push({ kind: 'p', html: pHtml, tag, dir, align });
            continue;
          }

          if (code === 0x0b) {
            acc.push({ ch: ' ', fc: item.fc });
          } else if (code === 0x09) {
            acc.push({ ch: '  ', fc: item.fc });
          } else if (code >= 0x20 && code !== 0xfffc) {
            acc.push(item);
          }
        }

        if (acc.length > 0) {
          const pHtml = renderRunEntries(acc).trim();
          if (pHtml) {
            const isAr = /[\u0600-\u06FF]/.test(pHtml.replace(/<[^>]+>/g, ''));
            items.push({
              kind: 'p',
              html: pHtml,
              tag: 'p',
              dir: isAr ? 'rtl' : 'ltr',
              align: isAr ? 'right' : 'left',
            });
          }
        }

        const outBlocks: string[] = [];
        let pendingCells: Array<Extract<StoryItem, { kind: 'cell' }>> = [];
        let tableRowsHtml: string[] = [];

        const flushRow = (colWidthsPct: number[]) => {
          if (pendingCells.length === 0) return;
          const tds = pendingCells
            .map((c, idx) => {
              const wStyle = colWidthsPct[idx] ? `width:${colWidthsPct[idx]}%;` : '';
              return `<td dir="${c.dir}" style="border:1px solid #cbd5e1;padding:6px 10px;text-align:${c.align};${wStyle}">${c.html}</td>`;
            })
            .join('');
          tableRowsHtml.push(`<tr>${tds}</tr>`);
          pendingCells = [];
        };

        const flushTable = () => {
          flushRow([]);
          if (tableRowsHtml.length > 0) {
            outBlocks.push(
              `<table style="width:100%;border-collapse:collapse;margin:12px 0;"><tbody>${tableRowsHtml.join('')}</tbody></table>`
            );
            tableRowsHtml = [];
          }
        };

        for (const it of items) {
          if (it.kind === 'cell') {
            pendingCells.push(it);
          } else if (it.kind === 'rowEnd') {
            flushRow(it.colWidthsPct);
          } else if (it.kind === 'break') {
            flushTable();
            outBlocks.push(
              '<div class="doc-page-break" style="border-top:2px dashed #cbd5e1;margin:20px 0;text-align:center;font-size:11px;color:#94a3b8;">——— فاصل صفحة ———</div>'
            );
          } else {
            flushTable();
            outBlocks.push(
              `<${it.tag} dir="${it.dir}" style="text-align:${it.align};">${it.html}</${it.tag}>`
            );
          }
        }
        flushTable();
        return outBlocks.join('');
      };

      const bodyEnd = ccpText > 0 ? Math.min(cpEntries.length, ccpText) : cpEntries.length;
      const bodySlice = cpEntries.slice(0, bodyEnd);
      const hddStart = ccpText + ccpFtn;
      const hddEnd = ccpHdd > 0 ? Math.min(cpEntries.length, hddStart + ccpHdd) : hddStart;
      const hddSlice = hddEnd > hddStart ? cpEntries.slice(hddStart, hddEnd) : [];
      const restSlice = hddEnd < cpEntries.length ? cpEntries.slice(hddEnd) : [];

      let bodyHtml = buildStoryHtml(bodySlice);
      if (restSlice.length > 0) {
        const extraHtml = buildStoryHtml(restSlice);
        if (extraHtml) bodyHtml += extraHtml;
      }
      if (extractedImages.length > 0) {
        // Place extracted header logo / images cleanly if not already embedded
        const imgBlocks = extractedImages
          .map((src) => `<p style="text-align:center;"><img src="${src}" alt="شعار أو صورة المستند" style="max-width:100%;height:auto;" /></p>`)
          .join('');
        bodyHtml = `${imgBlocks}${bodyHtml}`;
      }
      const headerHtml = hddSlice.length > 0 ? buildStoryHtml(hddSlice) : undefined;
      const html = bodyHtml || '<p dir="rtl">تم فتح مستند Word 97-2003 (.doc)</p>';
      const text = htmlToPlainText(html) || 'تم فتح مستند Word 97-2003 (.doc)';
      const templateDocxBuffer = await htmlToDocxBuffer(html, [], undefined, {
        headerHtml: headerHtml || undefined,
      });
      return { html, text, headerHtml: headerHtml || undefined, templateDocxBuffer };
    }

    const fallback = extractReadableRunsFromWordStream(streamBytes);
    const lines = fallback.split(/\n+/).map((l) => l.trim()).filter(Boolean);
    const text = lines.join('\n\n') || 'تم فتح مستند Word 97-2003 (.doc)';
    const html = (lines.length ? lines : [text])
      .map((l) => `<p dir="${/[\u0600-\u06FF]/.test(l) ? 'rtl' : 'ltr'}">${escapeHtml(l)}</p>`)
      .join('');
    const templateDocxBuffer = await htmlToDocxBuffer(html);
    return { html, text, templateDocxBuffer };
  } catch {
    const fallback = extractReadableRunsFromWordStream(bytes);
    const lines = fallback.split(/\n+/).map((l) => l.trim()).filter(Boolean);
    const text = lines.join('\n\n') || 'محتوى مستند Word (.doc)';
    const html = (lines.length ? lines : [text])
      .map((l) => `<p dir="${/[\u0600-\u06FF]/.test(l) ? 'rtl' : 'ltr'}">${escapeHtml(l)}</p>`)
      .join('');
    const templateDocxBuffer = await htmlToDocxBuffer(html);
    return { html, text, templateDocxBuffer };
  }
}

export function htmlToPlainText(html: string): string {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const blocks = Array.from(doc.body.querySelectorAll('h1,h2,h3,h4,p,li,div'));
  if (blocks.length === 0) {
    return doc.body.textContent?.trim() || '';
  }
  const seen = new Set<Element>();
  const lines: string[] = [];
  for (const el of blocks) {
    if (seen.has(el)) continue;
    const t = el.textContent?.trim();
    if (t) {
      const prefix = el.tagName === 'LI' ? '• ' : '';
      lines.push(prefix + t);
    }
    el.querySelectorAll('*').forEach((child) => seen.add(child));
  }
  return lines.join('\n\n');
}

function cssColorToHex(colorStr?: string | null): string | undefined {
  if (!colorStr) return undefined;
  const trimmed = colorStr.trim();
  if (trimmed.startsWith('#')) {
    const clean = trimmed.slice(1);
    if (clean.length === 3) {
      return clean
        .split('')
        .map((c) => c + c)
        .join('')
        .toUpperCase();
    }
    if (clean.length === 6) return clean.toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgbMatch) {
    const r = Number(rgbMatch[1]).toString(16).padStart(2, '0');
    const g = Number(rgbMatch[2]).toString(16).padStart(2, '0');
    const b = Number(rgbMatch[3]).toString(16).padStart(2, '0');
    return `${r}${g}${b}`.toUpperCase();
  }
  return undefined;
}

interface InlineStyleFlags {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlightColor?: string;
  font?: string;
  sizeHalfPt?: number;
}

function collectTextRuns(node: Node, inherited: InlineStyleFlags = {}): TextRun[] {
  if (node.nodeType === Node.TEXT_NODE) {
    const txt = node.textContent || '';
    if (!txt) return [];
    return [
      new TextRun({
        text: txt,
        bold: inherited.bold,
        italics: inherited.italics,
        underline: inherited.underline ? { type: UnderlineType.SINGLE } : undefined,
        strike: inherited.strike,
        color: inherited.color,
        shading: inherited.highlightColor
          ? { fill: inherited.highlightColor }
          : undefined,
        font: inherited.font,
        size: inherited.sizeHalfPt,
      }),
    ];
  }

  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const el = node as HTMLElement;
  const tag = el.tagName;
  if (tag === 'BR') return [new TextRun({ break: 1 })];

  const next: InlineStyleFlags = { ...inherited };
  if (tag === 'B' || tag === 'STRONG' || tag === 'H1' || tag === 'H2' || tag === 'H3' || tag === 'TH') {
    next.bold = true;
  }
  if (tag === 'I' || tag === 'EM') next.italics = true;
  if (tag === 'U') next.underline = true;
  if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') next.strike = true;

  if (el.style) {
    if (el.style.fontWeight === 'bold' || Number(el.style.fontWeight) >= 600) next.bold = true;
    if (el.style.fontStyle === 'italic') next.italics = true;
    if (el.style.textDecoration.includes('underline')) next.underline = true;
    if (el.style.textDecoration.includes('line-through')) next.strike = true;
    const cHex = cssColorToHex(el.style.color);
    if (cHex) next.color = cHex;
    const bgHex = cssColorToHex(el.style.backgroundColor);
    if (bgHex && bgHex !== 'FFFFFF' && bgHex !== '000000') {
      next.highlightColor = bgHex;
    }
    if (el.style.fontFamily) {
      next.font = el.style.fontFamily.replace(/["']/g, '').split(',')[0].trim();
    }
    if (el.style.fontSize) {
      const px = parseFloat(el.style.fontSize);
      if (!Number.isNaN(px) && px > 0) {
        next.sizeHalfPt = Math.round(px * 0.75 * 2);
      }
    }
  }

  // Handle legacy <font color="..." size="...">
  if (tag === 'FONT') {
    const col = el.getAttribute('color');
    const cHex = cssColorToHex(col);
    if (cHex) next.color = cHex;
    const face = el.getAttribute('face');
    if (face) next.font = face;
  }

  const runs: TextRun[] = [];
  el.childNodes.forEach((child) => {
    runs.push(...collectTextRuns(child, next));
  });
  return runs;
}

const DOCX_BAKE_SCALE = 3;

async function bakeAnnotationImage(
  ann: PlacedAnnotation,
  pagePtW = 595.28,
  pagePtH = 841.89
): Promise<{
  bytes: Uint8Array;
  widthPx: number;
  heightPx: number;
} | null> {
  const targetW = Math.max(96, Math.round(ann.width * pagePtW * DOCX_BAKE_SCALE));
  const targetH = Math.max(64, Math.round(ann.height * pagePtH * DOCX_BAKE_SCALE));
  const rotRad = ((ann.rotation || 0) * Math.PI) / 180;
  const cos = Math.abs(Math.cos(rotRad));
  const sin = Math.abs(Math.sin(rotRad));
  const boxW = Math.ceil(targetW * cos + targetH * sin);
  const boxH = Math.ceil(targetW * sin + targetH * cos);

  const canvas = document.createElement('canvas');
  canvas.width = boxW;
  canvas.height = boxH;
  const ctx = canvas.getContext('2d')!;
  ctx.clearRect(0, 0, boxW, boxH);
  ctx.globalAlpha = ann.opacity !== undefined ? Math.max(0.1, Math.min(1, ann.opacity)) : 1;
  ctx.translate(boxW / 2, boxH / 2);
  ctx.rotate(rotRad);

  if (ann.type === 'signature' && ann.imageDataUrl) {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = reject;
      el.src = ann.imageDataUrl!;
    });
    const natW = img.naturalWidth || targetW;
    const natH = img.naturalHeight || targetH;
    const fitScale = Math.min(targetW / natW, targetH / natH);
    const drawW = natW * fitScale;
    const drawH = natH * fitScale;
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(img, -drawW / 2, -drawH / 2, drawW, drawH);
  } else if ((ann.type === 'text' || ann.type === 'date') && ann.text) {
    ctx.fillStyle = ann.color || '#0F172A';
    ctx.font = `bold ${Math.max(28, Math.round(targetH * 0.55))}px Cairo, Arial, sans-serif`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.direction = /[\u0600-\u06FF]/.test(ann.text) ? 'rtl' : 'ltr';
    ctx.fillText(ann.text, 0, 0, targetW - 24);
  } else if (ann.type === 'check') {
    ctx.strokeStyle = ann.color || '#15803D';
    ctx.lineWidth = Math.max(10, Math.min(targetW, targetH) * 0.16);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(-targetW * 0.28, 0);
    ctx.lineTo(-targetW * 0.05, targetH * 0.24);
    ctx.lineTo(targetW * 0.3, -targetH * 0.24);
    ctx.stroke();
  } else if (ann.type === 'highlight') {
    ctx.globalAlpha *= 0.45;
    ctx.fillStyle = ann.color || '#FDE047';
    ctx.fillRect(-targetW / 2, -targetH / 2, targetW, targetH);
  } else {
    return null;
  }

  const pngUrl = canvas.toDataURL('image/png');
  const ab = await (await fetch(pngUrl)).arrayBuffer();
  return { bytes: new Uint8Array(ab), widthPx: boxW, heightPx: boxH };
}

async function dataUrlToEmbeddedImageRun(src: string): Promise<ImageRun | null> {
  if (!src) return null;
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = reject;
      el.src = src;
    });
    const natW = img.naturalWidth || 400;
    const natH = img.naturalHeight || 300;
    const maxW = 540;
    const scale = natW > maxW ? maxW / natW : 1;
    const drawW = Math.max(24, Math.round(natW * scale));
    const drawH = Math.max(24, Math.round(natH * scale));

    const canvas = document.createElement('canvas');
    canvas.width = natW;
    canvas.height = natH;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0, natW, natH);
    const pngUrl = canvas.toDataURL('image/png');
    const ab = await (await fetch(pngUrl)).arrayBuffer();

    return new ImageRun({
      data: new Uint8Array(ab),
      type: 'png',
      transformation: {
        width: drawW,
        height: drawH,
      },
    });
  } catch {
    return null;
  }
}

function ensureDocxNamespaces(docXml: string): string {
  const match = docXml.match(/<w:document\b([^>]*)>/);
  if (!match) return docXml;
  let attrs = match[1];
  const required: Array<[string, string]> = [
    ['xmlns:wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
    ['xmlns:a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
    ['xmlns:pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'],
    ['xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
  ];
  for (const [key, uri] of required) {
    if (!attrs.includes(`${key}=`)) {
      attrs += ` ${key}="${uri}"`;
    }
  }
  return docXml.replace(/<w:document\b([^>]*)>/, `<w:document${attrs}>`);
}

function findPageAnchorParagraphEnds(docXml: string): number[] {
  const bodyMatch = /<w:body\b[^>]*>/.exec(docXml);
  if (!bodyMatch) return [];
  let idx = bodyMatch.index + bodyMatch[0].length;
  let depth = 0;
  const pageEnds: number[] = [];
  let needNextPageAnchor = true;

  while (idx < docXml.length) {
    const nextLt = docXml.indexOf('<', idx);
    if (nextLt === -1) break;
    const nextGt = docXml.indexOf('>', nextLt);
    if (nextGt === -1) break;

    const tag = docXml.slice(nextLt, nextGt + 1);
    const isClose = tag.startsWith('</');
    const isSelfClose = tag.endsWith('/>') || tag.startsWith('<?');

    if (tag.startsWith('</w:body>')) break;

    if (!isClose && !isSelfClose) {
      if (depth === 0 && /^<w:p(?:\s|>)/.test(tag)) {
        let pDepth = 1;
        let scan = nextGt + 1;
        let pCloseLt = -1;
        let pCloseGt = -1;
        while (scan < docXml.length && pDepth > 0) {
          const lt = docXml.indexOf('<', scan);
          if (lt === -1) break;
          const gt = docXml.indexOf('>', lt);
          if (gt === -1) break;
          const innerTag = docXml.slice(lt, gt + 1);
          if (/^<w:p(?:\s|>)/.test(innerTag) && !innerTag.endsWith('/>')) {
            pDepth++;
          } else if (innerTag === '</w:p>') {
            pDepth--;
            if (pDepth === 0) {
              pCloseLt = lt;
              pCloseGt = gt;
              break;
            }
          }
          scan = gt + 1;
        }
        if (pCloseLt === -1) break;
        const pInner = docXml.slice(nextGt + 1, pCloseLt);
        if (needNextPageAnchor) {
          pageEnds.push(pCloseLt);
          needNextPageAnchor = false;
        }
        if (
          /<w:br\b[^>]*w:type="page"/.test(pInner) ||
          /<w:lastRenderedPageBreak\b/.test(pInner) ||
          /<w:sectPr\b/.test(pInner)
        ) {
          needNextPageAnchor = true;
        }
        idx = pCloseGt + 1;
        continue;
      }
      depth++;
    } else if (isClose) {
      depth = Math.max(0, depth - 1);
    }

    idx = nextGt + 1;
  }
  return pageEnds;
}

function sanitizeSessionPrefix(sessionId?: string): string {
  if (!sessionId) return '';
  return sessionId.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 32);
}

function stripInjectedAnnotationsForSession(
  docXml: string,
  sessionId?: string
): { xml: string; removedCount: number } {
  const safeSession = sanitizeSessionPrefix(sessionId);
  const targetMarker = safeSession
    ? `MostanadatiSig_${safeSession}_`
    : 'MostanadatiAnnotation_';

  // If no sessionId passed, strip both legacy MostanadatiAnnotation_ and any MostanadatiSig_ if requested explicitly
  let out = '';
  let cursor = 0;
  let removedCount = 0;
  while (cursor < docXml.length) {
    const startIdx = docXml.indexOf('<w:r', cursor);
    if (startIdx === -1) {
      out += docXml.slice(cursor);
      break;
    }
    const nextChar = docXml[startIdx + 4];
    if (nextChar !== '>' && nextChar !== ' ' && nextChar !== '\t' && nextChar !== '\n' && nextChar !== '/') {
      out += docXml.slice(cursor, startIdx + 4);
      cursor = startIdx + 4;
      continue;
    }
    const selfGt = docXml.indexOf('>', startIdx);
    if (selfGt === -1) {
      out += docXml.slice(cursor);
      break;
    }
    if (docXml[selfGt - 1] === '/') {
      out += docXml.slice(cursor, selfGt + 1);
      cursor = selfGt + 1;
      continue;
    }

    let rDepth = 1;
    let scan = selfGt + 1;
    let endIdx = -1;
    while (scan < docXml.length && rDepth > 0) {
      const lt = docXml.indexOf('<', scan);
      if (lt === -1) break;
      const gt = docXml.indexOf('>', lt);
      if (gt === -1) break;
      const tag = docXml.slice(lt, gt + 1);
      if (/^<w:r(?:\s|>)/.test(tag) && !tag.endsWith('/>')) {
        rDepth++;
      } else if (tag === '</w:r>') {
        rDepth--;
        if (rDepth === 0) {
          endIdx = gt + 1;
          break;
        }
      }
      scan = gt + 1;
    }

    if (endIdx === -1) {
      out += docXml.slice(cursor);
      break;
    }

    const runBlock = docXml.slice(startIdx, endIdx);
    const matchesTarget = safeSession
      ? runBlock.includes(targetMarker) || runBlock.includes('MostanadatiAnnotation_')
      : runBlock.includes('MostanadatiAnnotation_') || runBlock.includes('MostanadatiSig_');
    if (matchesTarget && runBlock.includes('<w:drawing>')) {
      out += docXml.slice(cursor, startIdx);
      cursor = endIdx;
      removedCount++;
    } else {
      out += docXml.slice(cursor, selfGt + 1);
      cursor = selfGt + 1;
    }
  }
  return { xml: out, removedCount };
}

function normalizeCompareText(s: string): string {
  return s.replace(/\s+/g, ' ').trim();
}

function escapeXmlText(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function extractParagraphBlocksFromHtml(html: string): string[] {
  const dom = new DOMParser().parseFromString(html, 'text/html');
  const blocks = Array.from(dom.body.querySelectorAll('h1,h2,h3,h4,p,li,div,td,th'));
  const seen = new Set<Element>();
  const lines: string[] = [];
  for (const el of blocks) {
    if (seen.has(el)) continue;
    if ((el as HTMLElement).classList?.contains('doc-page-break')) {
      el.querySelectorAll('*').forEach((c) => seen.add(c));
      continue;
    }
    if ((el.tagName === 'TD' || el.tagName === 'TH') && el.querySelector('p,div,h1,h2,h3,h4,li')) {
      continue;
    }
    const txt = normalizeCompareText(el.textContent || '');
    if (txt) lines.push(txt);
    el.querySelectorAll('*').forEach((c) => seen.add(c));
  }
  if (lines.length === 0) {
    const raw = normalizeCompareText(dom.body.textContent || '');
    if (raw) lines.push(raw);
  }
  return lines;
}

type DiffOp =
  | { type: 'keep'; beforeIdx: number; afterIdx: number }
  | { type: 'replace'; beforeIdx: number; afterIdx: number }
  | { type: 'delete'; beforeIdx: number }
  | { type: 'insert'; afterIdx: number; afterBeforeIdx: number };

function computeParagraphDiff(before: string[], after: string[]): DiffOp[] {
  const n = before.length;
  const m = after.length;
  const dp: number[][] = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      if (before[i] === after[j]) {
        dp[i][j] = 1 + dp[i + 1][j + 1];
      } else {
        dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
  }

  // Extract LCS matched anchors
  const anchors: Array<{ bi: number; ai: number }> = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (before[i] === after[j]) {
      anchors.push({ bi: i, ai: j });
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      i++;
    } else {
      j++;
    }
  }

  const ops: DiffOp[] = [];
  let prevB = -1;
  let prevA = -1;
  const allAnchors = [...anchors, { bi: n, ai: m }];

  for (const anc of allAnchors) {
    const gapBStart = prevB + 1;
    const gapAStart = prevA + 1;
    const gapBCount = anc.bi - gapBStart;
    const gapACount = anc.ai - gapAStart;
    const paired = Math.min(gapBCount, gapACount);

    for (let k = 0; k < paired; k++) {
      ops.push({ type: 'replace', beforeIdx: gapBStart + k, afterIdx: gapAStart + k });
    }
    for (let k = paired; k < gapBCount; k++) {
      ops.push({ type: 'delete', beforeIdx: gapBStart + k });
    }
    for (let k = paired; k < gapACount; k++) {
      ops.push({
        type: 'insert',
        afterIdx: gapAStart + k,
        afterBeforeIdx: paired > 0 ? gapBStart + paired - 1 : prevB,
      });
    }

    if (anc.bi < n && anc.ai < m) {
      ops.push({ type: 'keep', beforeIdx: anc.bi, afterIdx: anc.ai });
    }
    prevB = anc.bi;
    prevA = anc.ai;
  }

  return ops;
}

export function analyzeWordHtmlDiff(
  initialHtml: string,
  editedHtml: string
): {
  mode: 'unchanged' | 'in_place_ops' | 'modified';
  deletedLines: string[];
  deletedImageCount: number;
  ops: DiffOp[];
  beforeLines: string[];
  afterLines: string[];
} {
  const beforeDom = new DOMParser().parseFromString(initialHtml, 'text/html');
  const afterDom = new DOMParser().parseFromString(editedHtml, 'text/html');
  const beforeImgs = beforeDom.body.querySelectorAll('img').length;
  const afterImgs = afterDom.body.querySelectorAll('img').length;
  const deletedImageCount = Math.max(0, beforeImgs - afterImgs);

  if (afterImgs > beforeImgs) {
    return {
      mode: 'modified',
      deletedLines: [],
      deletedImageCount: 0,
      ops: [],
      beforeLines: [],
      afterLines: [],
    };
  }

  // If user added a brand-new <table> in Rich Editor that didn't exist before, fallback to full rebuild
  if (afterDom.body.querySelectorAll('table').length > beforeDom.body.querySelectorAll('table').length) {
    return {
      mode: 'modified',
      deletedLines: [],
      deletedImageCount: 0,
      ops: [],
      beforeLines: [],
      afterLines: [],
    };
  }

  const beforeLines = extractParagraphBlocksFromHtml(initialHtml);
  const afterLines = extractParagraphBlocksFromHtml(editedHtml);

  if (
    beforeLines.length === afterLines.length &&
    beforeLines.every((line, idx) => line === afterLines[idx]) &&
    deletedImageCount === 0
  ) {
    return {
      mode: 'unchanged',
      deletedLines: [],
      deletedImageCount: 0,
      ops: [],
      beforeLines,
      afterLines,
    };
  }

  const ops = computeParagraphDiff(beforeLines, afterLines);
  const deletedLines = ops
    .filter((op): op is Extract<DiffOp, { type: 'delete' }> => op.type === 'delete')
    .map((op) => beforeLines[op.beforeIdx]);

  return {
    mode: 'in_place_ops',
    deletedLines,
    deletedImageCount,
    ops,
    beforeLines,
    afterLines,
  };
}

function extractTextFromParagraphXml(pXml: string): string {
  try {
    const wrapped = `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${pXml}</root>`;
    const parsed = new DOMParser().parseFromString(wrapped, 'application/xml');
    const texts = Array.from(parsed.getElementsByTagName('*'))
      .filter((el) => el.localName === 't')
      .map((el) => el.textContent || '')
      .join('');
    return normalizeCompareText(texts);
  } catch {
    return '';
  }
}

function replaceTextInsideParagraphXml(pXml: string, newText: string): string {
  // Preserve <w:p ...>, <w:pPr>...</w:pPr>, any <w:drawing>/<w:pict>/<w:br/> runs,
  // and preserve leading/trailing run formatting where prefix/suffix text didn't change!
  const pOpenMatch = pXml.match(/^<w:p\b[^>]*>/);
  if (!pOpenMatch) return pXml;

  interface RunToken {
    raw: string;
    rPr: string;
    text: string;
    isNonText: boolean;
  }

  const tokens: RunToken[] = [];
  let pPr = '';
  let cursor = pOpenMatch[0].length;
  const pCloseStart = pXml.lastIndexOf('</w:p>');
  const bodyEnd = pCloseStart !== -1 ? pCloseStart : pXml.length;

  const pPrMatch = pXml.slice(cursor, bodyEnd).match(/^\s*(<w:pPr\b[\s\S]*?<\/w:pPr>)/);
  if (pPrMatch) {
    pPr = pPrMatch[1];
    cursor += pPrMatch[0].length;
  }

  while (cursor < bodyEnd) {
    const rStart = pXml.indexOf('<w:r', cursor);
    if (rStart === -1 || rStart >= bodyEnd) break;
    const nc = pXml[rStart + 4];
    if (nc !== '>' && nc !== ' ' && nc !== '\t' && nc !== '\n' && nc !== '/') {
      cursor = rStart + 4;
      continue;
    }
    const rClose = pXml.indexOf('</w:r>', rStart);
    if (rClose === -1 || rClose >= bodyEnd) break;
    const raw = pXml.slice(rStart, rClose + '</w:r>'.length);
    const rPrMatch = raw.match(/<w:rPr\b[\s\S]*?<\/w:rPr>/);
    const rPr = rPrMatch ? rPrMatch[0] : '';
    const hasSpecial =
      raw.includes('<w:drawing') ||
      raw.includes('<w:pict') ||
      raw.includes('<w:tab') ||
      raw.includes('<w:br');

    let runText = '';
    for (const m of raw.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)) {
      runText += m[1];
    }
    // Decode basic XML entities for accurate prefix/suffix matching
    runText = runText
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');

    tokens.push({
      raw,
      rPr,
      text: runText,
      isNonText: hasSpecial && runText === '',
    });
    cursor = rClose + '</w:r>'.length;
  }

  const textTokens = tokens.filter((t) => !t.isNonText && t.text.length > 0);
  const nonTextTokens = tokens.filter((t) => t.isNonText);

  if (textTokens.length === 0) {
    const fallbackRPr = tokens.find((t) => t.rPr)?.rPr || '';
    const newRun = `<w:r>${fallbackRPr}<w:t xml:space="preserve">${escapeXmlText(newText)}</w:t></w:r>`;
    return `${pOpenMatch[0]}${pPr}${nonTextTokens.map((t) => t.raw).join('')}${newRun}</w:p>`;
  }

  // Keep leading runs whose text matches the prefix of newText
  let remaining = newText;
  const keptPrefix: RunToken[] = [];
  let tIdx = 0;
  while (tIdx < textTokens.length && remaining.startsWith(textTokens[tIdx].text)) {
    keptPrefix.push(textTokens[tIdx]);
    remaining = remaining.slice(textTokens[tIdx].text.length);
    tIdx++;
  }

  // Keep trailing runs whose text matches the suffix of remaining
  const keptSuffix: RunToken[] = [];
  let endIdx = textTokens.length - 1;
  while (endIdx >= tIdx && remaining.endsWith(textTokens[endIdx].text)) {
    keptSuffix.unshift(textTokens[endIdx]);
    remaining = remaining.slice(0, remaining.length - textTokens[endIdx].text.length);
    endIdx--;
  }

  const midRPr =
    (tIdx <= endIdx ? textTokens[tIdx]?.rPr : undefined) ||
    textTokens[0]?.rPr ||
    '';

  const midRun = remaining
    ? `<w:r>${midRPr}<w:t xml:space="preserve">${escapeXmlText(remaining)}</w:t></w:r>`
    : '';

  return (
    `${pOpenMatch[0]}${pPr}` +
    nonTextTokens.map((t) => t.raw).join('') +
    keptPrefix.map((t) => t.raw).join('') +
    midRun +
    keptSuffix.map((t) => t.raw).join('') +
    `</w:p>`
  );
}

function buildInsertedParagraphXml(text: string): string {
  const isAr = /[\u0600-\u06FF]/.test(text);
  const pPr = isAr
    ? '<w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>'
    : '<w:pPr><w:jc w:val="left"/></w:pPr>';
  return `<w:p>${pPr}<w:r><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r></w:p>`;
}

interface LeafParagraphSpan {
  start: number;
  end: number;
  raw: string;
  text: string;
}

function scanLeafParagraphs(docXml: string): LeafParagraphSpan[] {
  const spans: LeafParagraphSpan[] = [];
  let cursor = 0;
  while (cursor < docXml.length) {
    const startIdx = docXml.indexOf('<w:p', cursor);
    if (startIdx === -1) break;
    const nc = docXml[startIdx + 4];
    if (nc !== '>' && nc !== ' ' && nc !== '\t' && nc !== '\n' && nc !== '/') {
      cursor = startIdx + 4;
      continue;
    }
    const gt = docXml.indexOf('>', startIdx);
    if (gt === -1) break;
    if (docXml[gt - 1] === '/') {
      cursor = gt + 1;
      continue;
    }

    let pDepth = 1;
    let scan = gt + 1;
    let closeEnd = -1;
    while (scan < docXml.length && pDepth > 0) {
      const lt = docXml.indexOf('<', scan);
      if (lt === -1) break;
      const tagGt = docXml.indexOf('>', lt);
      if (tagGt === -1) break;
      const tag = docXml.slice(lt, tagGt + 1);
      if (/^<w:p(?:\s|>)/.test(tag) && !tag.endsWith('/>')) {
        pDepth++;
      } else if (tag === '</w:p>') {
        pDepth--;
        if (pDepth === 0) {
          closeEnd = tagGt + 1;
          break;
        }
      }
      scan = tagGt + 1;
    }
    if (closeEnd === -1) break;

    const pBlock = docXml.slice(startIdx, closeEnd);
    const hasNestedP = /<w:p(?:\s|>)/.test(pBlock.slice(4));
    if (!hasNestedP) {
      const text = extractTextFromParagraphXml(pBlock);
      spans.push({ start: startIdx, end: closeEnd, raw: pBlock, text });
      cursor = closeEnd;
    } else {
      cursor = gt + 1;
    }
  }
  return spans;
}

function applyParagraphOpsToDocXml(
  docXml: string,
  ops: DiffOp[],
  beforeLines: string[],
  afterLines: string[],
  deletedImageCount = 0
): string {
  let currentXml = docXml;

  if (ops.length > 0) {
    const spans = scanLeafParagraphs(currentXml).filter((s) => s.text.length > 0);
    // Match each beforeLine to a leaf <w:p> span in document.xml (forward pass + unused fallback for out-of-order textboxes)
    const beforeToSpan = new Map<number, LeafParagraphSpan>();
    const usedSpanIdx = new Set<number>();
    let spanIdx = 0;
    for (let bi = 0; bi < beforeLines.length; bi++) {
      const target = beforeLines[bi];
      for (let s = spanIdx; s < spans.length; s++) {
        if (!usedSpanIdx.has(s) && spans[s].text === target) {
          beforeToSpan.set(bi, spans[s]);
          usedSpanIdx.add(s);
          spanIdx = s + 1;
          break;
        }
      }
    }
    for (let bi = 0; bi < beforeLines.length; bi++) {
      if (beforeToSpan.has(bi)) continue;
      const target = beforeLines[bi];
      const compactTarget = target.replace(/\s+/g, '');
      let foundIdx = spans.findIndex((sp, idx) => !usedSpanIdx.has(idx) && sp.text === target);
      if (foundIdx === -1 && compactTarget.length > 0) {
        foundIdx = spans.findIndex(
          (sp, idx) => !usedSpanIdx.has(idx) && sp.text.replace(/\s+/g, '') === compactTarget
        );
      }
      if (foundIdx !== -1) {
        beforeToSpan.set(bi, spans[foundIdx]);
        usedSpanIdx.add(foundIdx);
      }
    }

    // Build reverse-ordered XML edits
    const edits: Array<{ start: number; end: number; replacement: string }> = [];
    for (const op of ops) {
      if (op.type === 'delete') {
        const sp = beforeToSpan.get(op.beforeIdx);
        if (sp) edits.push({ start: sp.start, end: sp.end, replacement: '' });
      } else if (op.type === 'replace') {
        const sp = beforeToSpan.get(op.beforeIdx);
        if (sp) {
          edits.push({
            start: sp.start,
            end: sp.end,
            replacement: replaceTextInsideParagraphXml(sp.raw, afterLines[op.afterIdx]),
          });
        }
      } else if (op.type === 'insert') {
        const newParaXml = buildInsertedParagraphXml(afterLines[op.afterIdx]);
        const anchorSpan =
          op.afterBeforeIdx >= 0 ? beforeToSpan.get(op.afterBeforeIdx) : undefined;
        if (anchorSpan) {
          edits.push({ start: anchorSpan.end, end: anchorSpan.end, replacement: newParaXml });
        } else {
          const sectIdx = currentXml.lastIndexOf('<w:sectPr');
          const bodyEndIdx = currentXml.lastIndexOf('</w:body>');
          const pos = sectIdx !== -1 ? sectIdx : bodyEndIdx;
          if (pos !== -1) {
            edits.push({ start: pos, end: pos, replacement: newParaXml });
          }
        }
      }
    }

    edits.sort((a, b) => b.start - a.start || b.end - a.end);
    for (const e of edits) {
      currentXml = currentXml.slice(0, e.start) + e.replacement + currentXml.slice(e.end);
    }
  }

  // If images were deleted in the Word editor, remove matching trailing image-only paragraphs
  if (deletedImageCount > 0) {
    const imgRanges = scanLeafParagraphs(currentXml).filter(
      (s) =>
        !s.raw.includes('MostanadatiAnnotation_') &&
        !s.raw.includes('MostanadatiSig_') &&
        (s.raw.includes('<w:drawing') || s.raw.includes('<w:pict')) &&
        s.text === ''
    );
    const toStrip = imgRanges.slice(-deletedImageCount);
    for (let i = toStrip.length - 1; i >= 0; i--) {
      const r = toStrip[i];
      currentXml = currentXml.slice(0, r.start) + currentXml.slice(r.end);
    }
  }

  return currentXml;
}

export async function applyInPlaceDocxTextEdits(
  originalBuffer: ArrayBuffer,
  ops: DiffOp[],
  beforeLines: string[],
  afterLines: string[],
  annotations: PlacedAnnotation[] = [],
  deletedImageCount = 0,
  sessionId?: string
): Promise<ArrayBuffer> {
  if (ops.length === 0 && deletedImageCount === 0) {
    return injectAnnotationsIntoDocxBuffer(originalBuffer, annotations, sessionId);
  }
  try {
    const zip = await JSZip.loadAsync(originalBuffer.slice(0));
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) {
      return injectAnnotationsIntoDocxBuffer(originalBuffer, annotations, sessionId);
    }
    const docXml = await docXmlFile.async('string');
    const updatedXml = applyParagraphOpsToDocXml(
      docXml,
      ops,
      beforeLines,
      afterLines,
      deletedImageCount
    );
    zip.file('word/document.xml', updatedXml);
    const updatedBuf = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    return injectAnnotationsIntoDocxBuffer(updatedBuf, annotations, sessionId);
  } catch {
    return injectAnnotationsIntoDocxBuffer(originalBuffer, annotations, sessionId);
  }
}

export async function injectAnnotationsIntoDocxBuffer(
  originalBuffer: ArrayBuffer,
  annotations: PlacedAnnotation[] = [],
  sessionId?: string
): Promise<ArrayBuffer> {
  const activeAnns = annotations.filter(
    (a) =>
      a.type === 'signature' ||
      a.type === 'text' ||
      a.type === 'date' ||
      a.type === 'check' ||
      a.type === 'highlight'
  );

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(originalBuffer.slice(0));
  } catch {
    return originalBuffer.slice(0);
  }

  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    return originalBuffer.slice(0);
  }

  const safeSession = sanitizeSessionPrefix(sessionId);
  let docXml = await docXmlFile.async('string');
  const { xml: strippedXml, removedCount } = stripInjectedAnnotationsForSession(docXml, sessionId);
  docXml = strippedXml;
  const hadPriorInjected = removedCount > 0;

  // Clean up only orphaned media files & rels for THIS session (preserving any earlier signers' embedded images!)
  const relsPath = 'word/_rels/document.xml.rels';
  let relsXml =
    (await zip.file(relsPath)?.async('string')) ||
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  const mediaPrefix = safeSession ? `mostanadati_${safeSession}_` : 'mostanadati_';
  const relRegex = safeSession
    ? new RegExp(`<Relationship\\b[^>]*Target="media\\/${mediaPrefix}[^"]+"[^>]*\\/?>`, 'gi')
    : /<Relationship\b[^>]*Target="media\/mostanadati_[^"]+"[^>]*\/?>/gi;
  const hadOldMediaRels = relRegex.test(relsXml);
  if (hadOldMediaRels) {
    relsXml = relsXml.replace(relRegex, '');
    zip.file(relsPath, relsXml);
  }
  Object.keys(zip.files).forEach((filePath) => {
    if (
      safeSession
        ? filePath.startsWith(`word/media/${mediaPrefix}`)
        : /^word\/media\/mostanadati_/i.test(filePath)
    ) {
      zip.remove(filePath);
    }
  });

  if (activeAnns.length === 0) {
    if (!hadPriorInjected && !hadOldMediaRels) {
      return originalBuffer.slice(0);
    }
    zip.file('word/document.xml', docXml);
    return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }

  docXml = ensureDocxNamespaces(docXml);

  // Determine exact page dimensions in twips -> points & EMUs (1 twip = 635 EMUs, 1 pt = 20 twips)
  const pgSzMatch = docXml.match(/<w:pgSz\b([^>]*)\/?>/);
  let pageTwipsW = 11906;
  let pageTwipsH = 16838;
  if (pgSzMatch) {
    const wAttr = pgSzMatch[1].match(/\bw:w="(\d+)"/);
    const hAttr = pgSzMatch[1].match(/\bw:h="(\d+)"/);
    if (wAttr) pageTwipsW = Number(wAttr[1]) || 11906;
    if (hAttr) pageTwipsH = Number(hAttr[1]) || 16838;
  }
  const pagePtW = pageTwipsW / 20;
  const pagePtH = pageTwipsH / 20;
  const pageWidthEmu = pageTwipsW * 635;
  const pageHeightEmu = pageTwipsH * 635;

  // Ensure PNG mime type is registered in [Content_Types].xml
  const contentTypesFile = zip.file('[Content_Types].xml');
  if (contentTypesFile) {
    let ctXml = await contentTypesFile.async('string');
    if (!/Extension="png"/i.test(ctXml)) {
      ctXml = ctXml.replace(
        '</Types>',
        '<Default Extension="png" ContentType="image/png"/></Types>'
      );
      zip.file('[Content_Types].xml', ctXml);
    }
  }

  let maxRid = 0;
  for (const m of relsXml.matchAll(/Id="rId(\d+)"/g)) {
    maxRid = Math.max(maxRid, Number(m[1]));
  }

  let maxDocPrId = 1000;
  for (const m of docXml.matchAll(/<(?:wp:docPr|pic:cNvPr)\b[^>]*\bid="(\d+)"/g)) {
    maxDocPrId = Math.max(maxDocPrId, Number(m[1]));
  }

  let maxRelHeight = 251659264;
  for (const m of docXml.matchAll(/<wp:anchor\b[^>]*\brelativeHeight="(\d+)"/g)) {
    maxRelHeight = Math.max(maxRelHeight, Number(m[1]));
  }

  const runsByPage = new Map<number, string[]>();
  const stampTag = Date.now().toString(36);
  const docPrPrefix = safeSession
    ? `MostanadatiSig_${safeSession}_`
    : 'MostanadatiAnnotation_';

  for (let i = 0; i < activeAnns.length; i++) {
    const ann = activeAnns[i];
    const baked = await bakeAnnotationImage(ann, pagePtW, pagePtH);
    if (!baked) continue;

    maxRid += 1;
    maxDocPrId += 1;
    const picId = maxDocPrId;
    maxDocPrId += 1;
    const rId = `rId${maxRid}`;
    const mediaName = `${mediaPrefix}${stampTag}_${i + 1}.png`;
    zip.file(`word/media/${mediaName}`, baked.bytes);

    relsXml = relsXml.replace(
      '</Relationships>',
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${mediaName}"/></Relationships>`
    );

    const widthFrac = baked.widthPx / (pagePtW * DOCX_BAKE_SCALE);
    const heightFrac = baked.heightPx / (pagePtH * DOCX_BAKE_SCALE);
    const cxEmu = Math.max(91440, Math.round(widthFrac * pageWidthEmu));
    const cyEmu = Math.max(91440, Math.round(heightFrac * pageHeightEmu));
    const centerXEmu = (ann.x + ann.width / 2) * pageWidthEmu;
    const centerYEmu = (ann.y + ann.height / 2) * pageHeightEmu;
    const posXEmu = Math.max(0, Math.round(centerXEmu - cxEmu / 2));
    const posYEmu = Math.max(0, Math.round(centerYEmu - cyEmu / 2));

    const runXml =
      `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>` +
      `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${
        maxRelHeight + 16 + i
      }" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/>` +
      `<wp:positionH relativeFrom="page"><wp:posOffset>${posXEmu}</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="page"><wp:posOffset>${posYEmu}</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="${cxEmu}" cy="${cyEmu}"/>` +
      `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:wrapNone/>` +
      `<wp:docPr id="${picId}" name="${docPrPrefix}${i + 1}"/>` +
      `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:nvPicPr><pic:cNvPr id="${maxDocPrId}" name="${mediaName}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

    const pIdx = Math.max(0, ann.pageIndex || 0);
    const list = runsByPage.get(pIdx) || [];
    list.push(runXml);
    runsByPage.set(pIdx, list);
  }

  if (runsByPage.size === 0) {
    if (!hadPriorInjected && !hadOldMediaRels) {
      return originalBuffer.slice(0);
    }
    zip.file('word/document.xml', docXml);
    return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }

  const pageEnds = findPageAnchorParagraphEnds(docXml);
  if (pageEnds.length > 0) {
    const insertions = new Map<number, string>();
    for (const [pIdx, pageRuns] of runsByPage.entries()) {
      const anchorPos = pageEnds[Math.min(pIdx, pageEnds.length - 1)];
      insertions.set(anchorPos, (insertions.get(anchorPos) || '') + pageRuns.join(''));
    }
    const sortedPositions = Array.from(insertions.keys()).sort((a, b) => b - a);
    for (const pos of sortedPositions) {
      const chunk = insertions.get(pos) || '';
      docXml = docXml.slice(0, pos) + chunk + docXml.slice(pos);
    }
  } else {
    const bodyMatch = /<w:body\b[^>]*>/.exec(docXml);
    if (bodyMatch) {
      const insertPos = bodyMatch.index + bodyMatch[0].length;
      const allRuns = Array.from(runsByPage.values()).flat().join('');
      const paraXml = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="2" w:lineRule="exact"/></w:pPr>${allRuns}</w:p>`;
      docXml = docXml.slice(0, insertPos) + paraXml + docXml.slice(insertPos);
    }
  }

  zip.file(relsPath, relsXml);
  zip.file('word/document.xml', docXml);
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}

export interface HtmlToDocxOptions {
  headerHtml?: string;
  footerHtml?: string;
}

export async function htmlToDocxBuffer(
  html: string,
  annotations: PlacedAnnotation[] = [],
  sessionId?: string,
  options?: HtmlToDocxOptions
): Promise<ArrayBuffer> {
  const docDom = new DOMParser().parseFromString(html, 'text/html');
  const getAlignment = (el: Element, text: string) => {
    const styleAlign = (el as HTMLElement).style?.textAlign?.toLowerCase();
    if (styleAlign === 'center') return AlignmentType.CENTER;
    if (styleAlign === 'left') return AlignmentType.LEFT;
    if (styleAlign === 'right') return AlignmentType.RIGHT;
    if (styleAlign === 'justify') return AlignmentType.BOTH;
    const dir = el.getAttribute('dir');
    if (dir === 'ltr') return AlignmentType.LEFT;
    if (dir === 'rtl') return AlignmentType.RIGHT;
    return /[\u0600-\u06FF]/.test(text) ? AlignmentType.RIGHT : AlignmentType.LEFT;
  };

  const buildParagraphFromEl = (el: Element, prefix = ''): Paragraph => {
    const text = el.textContent || '';
    const tag = el.tagName;
    const dirAttr = el.getAttribute('dir');
    const isAr = dirAttr ? dirAttr === 'rtl' : /[\u0600-\u06FF]/.test(text);
    const heading =
      tag === 'H1'
        ? HeadingLevel.HEADING_1
        : tag === 'H2'
        ? HeadingLevel.HEADING_2
        : tag === 'H3'
        ? HeadingLevel.HEADING_3
        : undefined;

    const runs = collectTextRuns(el);
    if (prefix) {
      runs.unshift(new TextRun({ text: prefix, bold: true }));
    }
    if (runs.length === 0) {
      runs.push(new TextRun({ text: '' }));
    }

    const bgHex = cssColorToHex((el as HTMLElement).style?.backgroundColor);
    const shading =
      bgHex && bgHex !== 'FFFFFF'
        ? { fill: bgHex, type: ShadingType.CLEAR, color: 'auto' }
        : undefined;

    return new Paragraph({
      heading,
      alignment: getAlignment(el, text),
      bidirectional: isAr,
      shading,
      spacing: { after: 100 },
      children: runs,
    });
  };

  const buildBlocksFromContainer = async (rootEl: Element): Promise<Array<Paragraph | Table>> => {
    const out: Array<Paragraph | Table> = [];
    const elements = Array.from(rootEl.children);

    const pushBlock = async (el: Element, prefix = '') => {
      const tag = el.tagName;
      if (el.classList.contains('doc-page-break')) {
        out.push(new Paragraph({ children: [new PageBreak()] }));
        return;
      }

      if (tag === 'HR') {
        out.push(
          new Paragraph({
            border: {
              bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' },
            },
            children: [new TextRun({ text: '' })],
          })
        );
        return;
      }

      if (tag === 'IMG') {
        const src = (el as HTMLImageElement).getAttribute('src') || '';
        const imgRun = await dataUrlToEmbeddedImageRun(src);
        if (imgRun) {
          out.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [imgRun] }));
        }
        return;
      }

      if (tag === 'UL' || tag === 'OL') {
        const items = Array.from(el.querySelectorAll('li'));
        items.forEach((li, idx) => {
          const liPrefix = tag === 'OL' ? `${idx + 1}. ` : '• ';
          out.push(buildParagraphFromEl(li, liPrefix));
        });
        return;
      }

      if (tag === 'TABLE') {
        const rows = Array.from(el.querySelectorAll('tr'));
        if (rows.length > 0) {
          const tableDir = el.getAttribute('dir');
          const tableIsRtl = tableDir
            ? tableDir === 'rtl'
            : /[\u0600-\u06FF]/.test(el.textContent || '');
          const tableBorderStyle = (el as HTMLElement).style?.border || '';
          const noBorders = /border\s*:\s*(none|0)/i.test(tableBorderStyle);

          // Compute proportional column widths in DXA (page content width ~ 9638 dxa)
          const totalPageDxa = 9638;
          let maxCols = 0;
          const pctMatrix: number[][] = [];
          for (const tr of rows) {
            const cells = Array.from(tr.children).filter(
              (c) => c.tagName === 'TD' || c.tagName === 'TH'
            ) as HTMLElement[];
            let colSum = 0;
            const rowPcts: number[] = [];
            for (const c of cells) {
              const span = Math.max(1, Number(c.getAttribute('colspan') || 1));
              colSum += span;
              const wAttr = c.style?.width || c.getAttribute('width') || '';
              const pctM = wAttr.match(/(\d+(?:\.\d+)?)\s*%/);
              rowPcts.push(pctM ? Number(pctM[1]) : 0);
            }
            if (colSum > maxCols) maxCols = colSum;
            pctMatrix.push(rowPcts);
          }

          let colWidths: number[] | undefined;
          if (maxCols > 0) {
            const firstExact = pctMatrix.find(
              (r) => r.length === maxCols && r.every((v) => v > 0)
            );
            if (firstExact) {
              const sum = firstExact.reduce((a, b) => a + b, 0) || 100;
              colWidths = firstExact.map((p) => Math.max(360, Math.round((p / sum) * totalPageDxa)));
            } else {
              const each = Math.floor(totalPageDxa / maxCols);
              colWidths = Array.from({ length: maxCols }, () => each);
            }
          }

          const docxRows: TableRow[] = [];
          for (const tr of rows) {
            const cellEls = Array.from(tr.children).filter(
              (c) => c.tagName === 'TD' || c.tagName === 'TH'
            ) as HTMLElement[];
            const rowCells: TableCell[] = [];

            for (let cIdx = 0; cIdx < cellEls.length; cIdx++) {
              const cell = cellEls[cIdx];
              const isHeader = cell.tagName === 'TH';
              const colSpan = Math.max(1, Number(cell.getAttribute('colspan') || 1));
              const rowSpan = Math.max(1, Number(cell.getAttribute('rowspan') || 1));
              const bgHex =
                cssColorToHex(cell.style?.backgroundColor) ||
                cssColorToHex(cell.getAttribute('bgcolor')) ||
                (isHeader ? 'EFF6FF' : undefined);
              const cellNoBorder = noBorders || /border\s*:\s*(none|0)/i.test(cell.style?.border || '');
              const borderColor = cssColorToHex(cell.style?.borderColor) || 'CBD5E1';
              const borderObj = cellNoBorder
                ? { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
                : { style: BorderStyle.SINGLE, size: 4, color: borderColor };

              const cellChildren: Paragraph[] = [];
              const blockChildren = Array.from(cell.children).filter((ch) =>
                /^(P|H1|H2|H3|DIV|UL|OL)$/.test(ch.tagName)
              );
              if (blockChildren.length > 0) {
                for (const bc of blockChildren) {
                  cellChildren.push(buildParagraphFromEl(bc));
                }
              } else {
                const nestedImg = cell.querySelector('img');
                if (nestedImg) {
                  const imgRun = await dataUrlToEmbeddedImageRun(nestedImg.getAttribute('src') || '');
                  if (imgRun) {
                    cellChildren.push(
                      new Paragraph({ alignment: AlignmentType.CENTER, children: [imgRun] })
                    );
                  }
                }
                if ((cell.textContent || '').trim() || cellChildren.length === 0) {
                  cellChildren.push(buildParagraphFromEl(cell));
                }
              }

              const wAttr = cell.style?.width || cell.getAttribute('width') || '';
              const pctM = wAttr.match(/(\d+(?:\.\d+)?)\s*%/);
              const vAlignStr = cell.style?.verticalAlign?.toLowerCase();
              const verticalAlign =
                vAlignStr === 'middle'
                  ? VerticalAlign.CENTER
                  : vAlignStr === 'bottom'
                  ? VerticalAlign.BOTTOM
                  : VerticalAlign.TOP;

              rowCells.push(
                new TableCell({
                  columnSpan: colSpan > 1 ? colSpan : undefined,
                  rowSpan: rowSpan > 1 ? rowSpan : undefined,
                  verticalAlign,
                  width: pctM
                    ? { size: Math.min(100, Math.max(5, Math.round(Number(pctM[1])))), type: WidthType.PERCENTAGE }
                    : undefined,
                  shading:
                    bgHex && bgHex !== 'FFFFFF'
                      ? { fill: bgHex, type: ShadingType.CLEAR, color: 'auto' }
                      : undefined,
                  borders: {
                    top: borderObj,
                    bottom: borderObj,
                    left: borderObj,
                    right: borderObj,
                  },
                  margins: { top: 80, bottom: 80, left: 120, right: 120 },
                  children: cellChildren,
                })
              );
            }

            if (rowCells.length > 0) {
              docxRows.push(new TableRow({ children: rowCells }));
            }
          }

          if (docxRows.length > 0) {
            out.push(
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                layout: TableLayoutType.FIXED,
                columnWidths: colWidths,
                visuallyRightToLeft: tableIsRtl,
                rows: docxRows,
              })
            );
          }
        }
        return;
      }

      if (tag === 'DIV' || tag === 'SECTION' || tag === 'HEADER' || tag === 'FOOTER') {
        const hasBlocks = Array.from(el.children).some((ch) =>
          /^(P|H1|H2|H3|H4|TABLE|UL|OL|DIV|SECTION|HR|IMG)$/.test(ch.tagName)
        );
        if (hasBlocks) {
          for (const ch of Array.from(el.children)) {
            await pushBlock(ch, prefix);
          }
          return;
        }
      }

      const nestedImgs = Array.from(el.querySelectorAll('img'));
      const textContent = el.textContent?.trim() || '';
      if (textContent || nestedImgs.length === 0) {
        out.push(buildParagraphFromEl(el, prefix));
      }
      for (const imgEl of nestedImgs) {
        const src = imgEl.getAttribute('src') || '';
        const imgRun = await dataUrlToEmbeddedImageRun(src);
        if (imgRun) {
          out.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [imgRun] }));
        }
      }
    };

    if (elements.length === 0) {
      const text = rootEl.textContent || '';
      text.split(/\n+/).forEach((line) => {
        const clean = line.trim();
        if (!clean) return;
        const isAr = /[\u0600-\u06FF]/.test(clean);
        out.push(
          new Paragraph({
            alignment: isAr ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: isAr,
            children: [new TextRun({ text: clean })],
          })
        );
      });
    } else {
      for (const el of elements) {
        await pushBlock(el);
      }
    }
    return out;
  };

  const children = await buildBlocksFromContainer(docDom.body);
  if (children.length === 0) {
    children.push(new Paragraph({ text: '' }));
  }

  let defaultHeader: Header | undefined;
  if (options?.headerHtml?.trim()) {
    const hDom = new DOMParser().parseFromString(options.headerHtml, 'text/html');
    const hChildren = await buildBlocksFromContainer(hDom.body);
    if (hChildren.length > 0) defaultHeader = new Header({ children: hChildren });
  }

  let defaultFooter: Footer | undefined;
  if (options?.footerHtml?.trim()) {
    const fDom = new DOMParser().parseFromString(options.footerHtml, 'text/html');
    const fChildren = await buildBlocksFromContainer(fDom.body);
    if (fChildren.length > 0) defaultFooter = new Footer({ children: fChildren });
  }

  const wordDoc = new DocxDocument({
    sections: [
      {
        headers: defaultHeader ? { default: defaultHeader } : undefined,
        footers: defaultFooter ? { default: defaultFooter } : undefined,
        children,
      },
    ],
  });
  const blob = await Packer.toBlob(wordDoc);
  const baseBuffer = await blob.arrayBuffer();

  if (annotations.length > 0) {
    return injectAnnotationsIntoDocxBuffer(baseBuffer, annotations, sessionId);
  }
  return baseBuffer;
}

export function htmlToRtfString(html: string): string {
  const docDom = new DOMParser().parseFromString(html, 'text/html');
  const colors: string[] = [];
  const getColorIdx = (hex?: string): number => {
    if (!hex) return 0;
    const norm = hex.startsWith('#') ? hex.toUpperCase() : `#${hex.toUpperCase()}`;
    const existing = colors.indexOf(norm);
    if (existing !== -1) return existing + 1;
    colors.push(norm);
    return colors.length;
  };

  const encodeRtfText = (txt: string) => {
    let res = '';
    for (let i = 0; i < txt.length; i++) {
      const code = txt.charCodeAt(i);
      if (txt[i] === '\\' || txt[i] === '{' || txt[i] === '}') {
        res += '\\' + txt[i];
      } else if (code < 128) {
        res += txt[i];
      } else {
        const signed = code > 32767 ? code - 65536 : code;
        res += `\\u${signed}?`;
      }
    }
    return res;
  };

  const dataUrlToRtfPict = (src: string): string => {
    const m = src.match(/^data:image\/(png|jpe?g);base64,(.+)$/i);
    if (!m) return '';
    try {
      const bin = atob(m[2]);
      let hex = '';
      for (let i = 0; i < bin.length; i++) {
        hex += (bin.charCodeAt(i) & 0xff).toString(16).padStart(2, '0');
      }
      const blip = m[1].toLowerCase() === 'png' ? '\\pngblip' : '\\jpegblip';
      return `{\\pict${blip}\\picwgoal4500\\pichgoal2800 ${hex}}`;
    } catch {
      return '';
    }
  };

  const serializeRuns = (node: Node, flags: { b?: boolean; i?: boolean; u?: boolean; s?: boolean; cf?: number; fs?: number } = {}): string => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent || '';
      if (!txt) return '';
      let prefix = '';
      let suffix = '';
      if (flags.b) { prefix += '\\b '; suffix += '\\b0'; }
      if (flags.i) { prefix += '\\i '; suffix += '\\i0'; }
      if (flags.u) { prefix += '\\ul '; suffix += '\\ulnone'; }
      if (flags.s) { prefix += '\\strike '; suffix += '\\strike0'; }
      if (flags.cf) { prefix += `\\cf${flags.cf} `; suffix += '\\cf0'; }
      if (flags.fs) { prefix += `\\fs${flags.fs} `; }
      return `${prefix}${encodeRtfText(txt)}${suffix}`;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return '';
    const el = node as HTMLElement;
    const tag = el.tagName;
    if (tag === 'BR') return '\\line ';
    if (tag === 'IMG') return dataUrlToRtfPict(el.getAttribute('src') || '');

    const next = { ...flags };
    if (tag === 'B' || tag === 'STRONG' || tag === 'H1' || tag === 'H2' || tag === 'H3' || tag === 'TH') {
      next.b = true;
    }
    if (tag === 'I' || tag === 'EM') next.i = true;
    if (tag === 'U') next.u = true;
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') next.s = true;
    if (tag === 'H1') next.fs = 34;
    else if (tag === 'H2') next.fs = 28;

    const cHex = cssColorToHex(el.style?.color);
    if (cHex) next.cf = getColorIdx(cHex);
    if (el.style?.fontWeight === 'bold' || Number(el.style?.fontWeight) >= 600) next.b = true;
    if (el.style?.fontStyle === 'italic') next.i = true;
    if (el.style?.textDecoration?.includes('underline')) next.u = true;
    if (el.style?.fontSize) {
      const px = parseFloat(el.style.fontSize);
      if (!Number.isNaN(px) && px > 0) next.fs = Math.round(px * 0.75 * 2);
    }

    let out = '';
    el.childNodes.forEach((c) => {
      out += serializeRuns(c, next);
    });
    return out;
  };

  const parts: string[] = [];
  const emitPara = (el: Element, prefix = '') => {
    const txt = el.textContent || '';
    const dirAttr = el.getAttribute('dir');
    const isAr = dirAttr ? dirAttr === 'rtl' : /[\u0600-\u06FF]/.test(txt);
    const align = (el as HTMLElement).style?.textAlign?.toLowerCase();
    const jc =
      align === 'center' ? '\\qc' : align === 'left' ? '\\ql' : align === 'right' ? '\\qr' : align === 'justify' ? '\\qj' : isAr ? '\\qr' : '\\ql';
    const dir = isAr ? '\\rtlpar' : '\\ltrpar';
    const content = serializeRuns(el);
    if (!content.trim()) return;
    parts.push(`{\\pard${dir}${jc}\\fs24 ${prefix}${content}\\par}`);
  };

  const walk = (el: Element) => {
    const tag = el.tagName;
    if (el.classList.contains('doc-page-break')) {
      parts.push('\\page');
      return;
    }
    if (tag === 'TABLE') {
      const rows = Array.from(el.querySelectorAll('tr'));
      const totalTwips = 9300;
      for (const tr of rows) {
        const cells = Array.from(tr.children).filter(
          (c) => c.tagName === 'TD' || c.tagName === 'TH'
        ) as HTMLElement[];
        if (cells.length === 0) continue;
        const eachW = Math.floor(totalTwips / cells.length);
        let rowDef = '\\trowd\\trgaph108\\trrtl ';
        let accX = 0;
        for (let c = 0; c < cells.length; c++) {
          const wAttr = cells[c].style?.width || '';
          const pctM = wAttr.match(/(\d+(?:\.\d+)?)\s*%/);
          const cw = pctM ? Math.round((Number(pctM[1]) / 100) * totalTwips) : eachW;
          accX += cw;
          const bgHex =
            cssColorToHex(cells[c].style?.backgroundColor) ||
            (cells[c].tagName === 'TH' ? 'EFF6FF' : undefined);
          if (bgHex && bgHex !== 'FFFFFF') {
            rowDef += `\\clcbpat${getColorIdx(bgHex)}`;
          }
          rowDef += `\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx${accX}`;
        }
        const cellContent = cells
          .map((cell) => {
            const isAr = /[\u0600-\u06FF]/.test(cell.textContent || '');
            const jc = isAr ? '\\rtlpar\\qr' : '\\ltrpar\\ql';
            return `\\pard\\intbl${jc}\\fs22 ${serializeRuns(cell) || ' '}\\cell`;
          })
          .join('');
        parts.push(`{${rowDef}${cellContent}\\row}`);
      }
      return;
    }
    if (tag === 'UL' || tag === 'OL') {
      Array.from(el.querySelectorAll('li')).forEach((li, idx) => {
        emitPara(li, tag === 'OL' ? `${idx + 1}. ` : '• ');
      });
      return;
    }
    if (tag === 'DIV' && Array.from(el.children).some((c) => /^(P|H1|H2|H3|TABLE|UL|OL|DIV)$/.test(c.tagName))) {
      Array.from(el.children).forEach(walk);
      return;
    }
    emitPara(el);
  };

  const top = Array.from(docDom.body.children);
  if (top.length > 0) {
    top.forEach(walk);
  } else {
    (docDom.body.textContent || '')
      .split(/\n+/)
      .filter(Boolean)
      .forEach((line) => {
        const isAr = /[\u0600-\u06FF]/.test(line);
        parts.push(
          `{\\pard${isAr ? '\\rtlpar\\qr' : '\\ltrpar\\ql'}\\fs24 ${encodeRtfText(line)}\\par}`
        );
      });
  }

  const colorEntries = colors
    .map((hex) => {
      const clean = hex.replace('#', '');
      const r = parseInt(clean.slice(0, 2), 16) || 0;
      const g = parseInt(clean.slice(2, 4), 16) || 0;
      const b = parseInt(clean.slice(4, 6), 16) || 0;
      return `\\red${r}\\green${g}\\blue${b};`;
    })
    .join('');

  return `{\\rtf1\\ansi\\deff0\\uc1\n{\\fonttbl{\\f0\\fnil\\fcharset178 Cairo;}{\\f1\\fnil\\fcharset0 Arial;}}\n{\\colortbl;${colorEntries}}\n${parts.join('\n')}\n}`;
}

export async function htmlToLegacyDocBuffer(
  html: string,
  annotations: PlacedAnnotation[] = []
): Promise<ArrayBuffer> {
  let workingHtml = html;
  if (annotations.length > 0) {
    const extraStamps: string[] = [];
    for (const ann of annotations) {
      const baked = await bakeAnnotationImage(ann);
      if (!baked) continue;
      const b64 = bytesToBase64(baked.bytes);
      extraStamps.push(
        `<p style="text-align:center;"><img src="data:image/png;base64,${b64}" alt="توقيع" /></p>`
      );
    }
    if (extraStamps.length > 0) {
      workingHtml = `${workingHtml}${extraStamps.join('')}`;
    }
  }
  const rtf = htmlToRtfString(workingHtml);
  const bytes = new TextEncoder().encode(rtf);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}
