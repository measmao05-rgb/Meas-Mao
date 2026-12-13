import { useCallback, useEffect, useState } from 'react';
import QRCode from 'qrcode';
import {
  Check,
  Copy,
  Download,
  ExternalLink,
  Image as ImageIcon,
  QrCode,
  X,
} from 'lucide-react';
import { DEFAULT_SCHOOL_NAME } from '../constants/school';
import {
  copyTextToClipboard,
  isAiStudioPreviewUrl,
} from '../lib/links';
import schoolLogoImg from '../assets/school-logo.jpg';

interface QrCardProps {
  url: string;
  schoolName?: string;
  title?: string;
  subtitle?: string;
  footerHeadline?: string;
  footerSubline?: string;
  fileName?: string;
  compact?: boolean;
}

const CANVAS_KHMER_FONT =
  '"Kantumruy Pro", "Khmer OS Siemreap", "Siemreap", "Plus Jakarta Sans", sans-serif';

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = (err) => reject(err);
    img.src = src;
  });
}

function splitGraphemes(text: string): string[] {
  if (typeof Intl !== 'undefined' && 'Segmenter' in Intl) {
    const segmenter = new Intl.Segmenter('km', { granularity: 'grapheme' });
    return Array.from(segmenter.segment(text), (s) => s.segment);
  }
  return Array.from(text);
}

function trimWithEllipsis(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number
): string {
  if (ctx.measureText(text).width <= maxWidth) return text;
  const graphemes = splitGraphemes(text);
  let acc = '';
  for (const g of graphemes) {
    const next = acc + g;
    if (ctx.measureText(`${next}…`).width > maxWidth) break;
    acc = next;
  }
  return `${acc.trimEnd()}…`;
}

function wrapCanvasText(
  ctx: CanvasRenderingContext2D,
  rawText: string,
  maxWidth: number,
  maxLines: number
): string[] {
  const clean = rawText.replace(/\s+/g, ' ').trim();
  if (!clean) return [];

  const words = clean.split(' ');
  const lines: string[] = [];
  let current = '';

  for (let i = 0; i < words.length; i += 1) {
    const word = words[i];
    const candidate = current ? `${current} ${word}` : word;
    if (ctx.measureText(candidate).width <= maxWidth) {
      current = candidate;
      continue;
    }

    if (current) {
      if (lines.length + 1 >= maxLines) {
        const remaining = [current, ...words.slice(i)].join(' ');
        lines.push(trimWithEllipsis(ctx, remaining, maxWidth));
        return lines;
      }
      lines.push(current);
      current = '';
    }

    // Word itself exceeds maxWidth (common in Khmer without spaces)
    if (ctx.measureText(word).width > maxWidth) {
      const graphemes = splitGraphemes(word);
      let chunk = '';
      for (let gIdx = 0; gIdx < graphemes.length; gIdx += 1) {
        const nextChunk = chunk + graphemes[gIdx];
        if (ctx.measureText(nextChunk).width > maxWidth && chunk) {
          if (lines.length + 1 >= maxLines) {
            const rest = graphemes.slice(gIdx).join('') + (i + 1 < words.length ? ` ${words.slice(i + 1).join(' ')}` : '');
            lines.push(trimWithEllipsis(ctx, chunk + rest, maxWidth));
            return lines;
          }
          lines.push(chunk);
          chunk = graphemes[gIdx];
        } else {
          chunk = nextChunk;
        }
      }
      current = chunk;
    } else {
      current = word;
    }
  }

  if (current) {
    lines.push(trimWithEllipsis(ctx, current, maxWidth));
  }

  return lines.slice(0, maxLines);
}

const KHMER_FONT_SAMPLE = 'កខគឃងចឆជឈញដឋឌឍណតថទធនបផពភមយរលវសហឡអប្រព័ន្ធពិន្ទុ';

async function ensureCanvasKhmerFontsReady(): Promise<void> {
  if (typeof document === 'undefined' || !('fonts' in document)) return;
  try {
    await Promise.all([
      document.fonts.load('700 30px "Kantumruy Pro"', KHMER_FONT_SAMPLE),
      document.fonts.load('600 22px "Kantumruy Pro"', KHMER_FONT_SAMPLE),
      document.fonts.load('500 20px "Kantumruy Pro"', KHMER_FONT_SAMPLE),
      document.fonts.load('400 18px "Kantumruy Pro"', KHMER_FONT_SAMPLE),
    ]);
    await document.fonts.ready;
  } catch {
    // Fallback gracefully if font preload is interrupted
  }
}

async function renderSchoolQrCardPngBlob(params: {
  qrDataUrl: string;
  schoolName: string;
  title: string;
  subtitle: string;
  footerHeadline?: string;
  footerSubline?: string;
}): Promise<Blob | null> {
  await ensureCanvasKhmerFontsReady();

  const width = 840;
  const headerHeight = 178;
  const goldBarHeight = 6;
  const qrSize = 468;
  const qrBoxPad = 24;
  const footerHeight = 128;

  const measureCanvas = document.createElement('canvas');
  const mCtx = measureCanvas.getContext('2d');
  if (!mCtx) return null;

  const schoolText = (params.schoolName || DEFAULT_SCHOOL_NAME).trim() || DEFAULT_SCHOOL_NAME;
  mCtx.font = `700 29px ${CANVAS_KHMER_FONT}`;
  const schoolLines = wrapCanvasText(mCtx, schoolText, width - 208, 2);

  mCtx.font = `700 26px ${CANVAS_KHMER_FONT}`;
  const titleLines = wrapCanvasText(mCtx, params.title.trim() || 'QR Code', width - 112, 2);

  mCtx.font = `500 19px ${CANVAS_KHMER_FONT}`;
  const subtitleLines = params.subtitle.trim()
    ? wrapCanvasText(mCtx, params.subtitle.trim(), width - 120, 2)
    : [];

  const titleStartY = headerHeight + goldBarHeight + 52;
  const titleLineHeight = 40;
  const subtitleLineHeight = 31;
  const afterTitleY = titleStartY + Math.max(0, titleLines.length - 1) * titleLineHeight;
  const subtitleStartY = afterTitleY + (subtitleLines.length > 0 ? 38 : 0);
  const afterSubtitleY =
    subtitleLines.length > 0
      ? subtitleStartY + Math.max(0, subtitleLines.length - 1) * subtitleLineHeight
      : afterTitleY;

  const qrY = afterSubtitleY + 42 + qrBoxPad;
  const footerY = qrY + qrSize + qrBoxPad + 36;
  const height = footerY + footerHeight;

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  // Clean crisp card surface
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);

  // Navy top banner
  ctx.fillStyle = '#102454';
  ctx.fillRect(0, 0, width, headerHeight);

  // Gold accent bar
  ctx.fillStyle = '#C89B2B';
  ctx.fillRect(0, headerHeight, width, goldBarHeight);

  // School emblem circle
  try {
    const logo = await loadImage(schoolLogoImg);
    ctx.save();
    ctx.beginPath();
    ctx.arc(92, headerHeight / 2, 44, 0, Math.PI * 2);
    ctx.closePath();
    ctx.clip();
    ctx.drawImage(logo, 48, headerHeight / 2 - 44, 88, 88);
    ctx.restore();

    ctx.beginPath();
    ctx.arc(92, headerHeight / 2, 44, 0, Math.PI * 2);
    ctx.lineWidth = 3;
    ctx.strokeStyle = '#E9C46A';
    ctx.stroke();
  } catch {
    // Ignore logo draw error if unavailable
  }

  // Header School Name & Portal Kicker
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';
  ctx.fillStyle = '#FFFFFF';
  ctx.font = `700 ${schoolLines.length > 1 ? 25 : 29}px ${CANVAS_KHMER_FONT}`;
  const schoolBaseY = schoolLines.length > 1 ? 66 : 82;
  schoolLines.forEach((line, idx) => {
    ctx.fillText(line, 158, schoolBaseY + idx * 34);
  });

  ctx.fillStyle = '#FDE68A';
  ctx.font = `500 20px ${CANVAS_KHMER_FONT}`;
  ctx.fillText(
    'ប្រព័ន្ធស្រង់ពិន្ទុសិស្សតាមមុខវិជ្ជា',
    158,
    schoolLines.length > 1 ? 138 : 122
  );

  // Main Card Title & Wrapped Subtitle
  ctx.textAlign = 'center';
  ctx.fillStyle = '#102454';
  ctx.font = `700 26px ${CANVAS_KHMER_FONT}`;
  titleLines.forEach((line, idx) => {
    ctx.fillText(line, width / 2, titleStartY + idx * titleLineHeight);
  });

  if (subtitleLines.length > 0) {
    ctx.fillStyle = '#475569';
    ctx.font = `500 19px ${CANVAS_KHMER_FONT}`;
    subtitleLines.forEach((line, idx) => {
      ctx.fillText(line, width / 2, subtitleStartY + idx * subtitleLineHeight);
    });
  }

  // QR Frame & Image
  const qrX = (width - qrSize) / 2;
  ctx.fillStyle = '#F8FAFC';
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.roundRect(qrX - qrBoxPad, qrY - qrBoxPad, qrSize + qrBoxPad * 2, qrSize + qrBoxPad * 2, 24);
  ctx.fill();
  ctx.stroke();

  const qrImg = await loadImage(params.qrDataUrl);
  ctx.drawImage(qrImg, qrX, qrY, qrSize, qrSize);

  // Subtle Footer Strip
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, footerY, width, footerHeight);
  ctx.fillStyle = '#E2E8F0';
  ctx.fillRect(0, footerY, width, 1.5);

  ctx.fillStyle = '#0F172A';
  ctx.font = `600 20px ${CANVAS_KHMER_FONT}`;
  ctx.fillText(
    params.footerHeadline?.trim() ||
      'ស្កេន QR Code ដោយកាមេរ៉ា ឬ Telegram ដើម្បីបញ្ចូលពិន្ទុ',
    width / 2,
    footerY + 50
  );

  ctx.fillStyle = '#64748B';
  ctx.font = `400 17px ${CANVAS_KHMER_FONT}`;
  ctx.fillText(
    params.footerSubline?.trim() ||
      'លីងអចិន្ត្រៃយ៍ · ប្តូរខែ និងទទួលមុខងារថ្មីដោយស្វ័យប្រវត្តិ',
    width / 2,
    footerY + 86
  );

  // Subtle outer frame border
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 2;
  ctx.strokeRect(1, 1, width - 2, height - 2);

  return new Promise((resolve) => {
    canvas.toBlob((blob) => resolve(blob), 'image/png');
  });
}

export function TeacherQrCard({
  url,
  schoolName = DEFAULT_SCHOOL_NAME,
  title = 'QR Code សម្រាប់គ្រូបញ្ចូលពិន្ទុ',
  subtitle = 'ស្កេនដើម្បីបើកលីងអចិន្ត្រៃយ៍ (ប្តូរខែស្វ័យប្រវត្តិ)',
  footerHeadline,
  footerSubline,
  fileName = 'Teacher-QR.png',
  compact = false,
}: QrCardProps) {
  const activeSchoolName = schoolName.trim() || DEFAULT_SCHOOL_NAME;
  const [qrDataUrl, setQrDataUrl] = useState<string>('');
  const [cardPreviewUrl, setCardPreviewUrl] = useState<string>('');
  const [qrError, setQrError] = useState<boolean>(false);
  const [copiedImage, setCopiedImage] = useState<boolean>(false);
  const [copiedUrl, setCopiedUrl] = useState<boolean>(false);
  const [imageCopyUnsupported, setImageCopyUnsupported] = useState<boolean>(false);

  useEffect(() => {
    let active = true;
    setQrError(false);
    void QRCode.toDataURL(url, {
      width: 640,
      margin: 2,
      errorCorrectionLevel: 'M',
      color: {
        dark: '#102454',
        light: '#FFFFFF',
      },
    })
      .then((dataUrl) => {
        if (active) setQrDataUrl(dataUrl);
      })
      .catch(() => {
        if (active) setQrError(true);
      });

    return () => {
      active = false;
    };
  }, [url]);

  useEffect(() => {
    if (compact || !qrDataUrl) {
      setCardPreviewUrl('');
      return;
    }
    let active = true;
    let objectUrl = '';
    void renderSchoolQrCardPngBlob({
      qrDataUrl,
      schoolName: activeSchoolName,
      title,
      subtitle,
      footerHeadline,
      footerSubline,
    })
      .then((blob) => {
        if (!active || !blob) return;
        objectUrl = URL.createObjectURL(blob);
        setCardPreviewUrl(objectUrl);
      })
      .catch(() => {
        // Keep raw qrDataUrl fallback
      });
    return () => {
      active = false;
      if (objectUrl) {
        URL.revokeObjectURL(objectUrl);
      }
    };
  }, [activeSchoolName, compact, footerHeadline, footerSubline, qrDataUrl, subtitle, title]);

  const handleDownloadPng = useCallback(async () => {
    if (!qrDataUrl) return;
    try {
      const blob = await renderSchoolQrCardPngBlob({
        qrDataUrl,
        schoolName: activeSchoolName,
        title,
        subtitle,
        footerHeadline,
        footerSubline,
      });
      const href = blob ? URL.createObjectURL(blob) : qrDataUrl;
      const link = document.createElement('a');
      link.href = href;
      link.download = fileName;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      if (blob) {
        setTimeout(() => URL.revokeObjectURL(href), 1500);
      }
    } catch {
      const link = document.createElement('a');
      link.href = qrDataUrl;
      link.download = fileName;
      link.click();
    }
  }, [activeSchoolName, fileName, footerHeadline, footerSubline, qrDataUrl, subtitle, title]);

  const handleCopyQrImage = useCallback(async () => {
    if (!qrDataUrl) return;
    try {
      if (
        typeof ClipboardItem === 'undefined' ||
        !navigator.clipboard ||
        typeof navigator.clipboard.write !== 'function'
      ) {
        setImageCopyUnsupported(true);
        return;
      }
      const blob = await renderSchoolQrCardPngBlob({
        qrDataUrl,
        schoolName: activeSchoolName,
        title,
        subtitle,
        footerHeadline,
        footerSubline,
      });
      if (!blob) {
        setImageCopyUnsupported(true);
        return;
      }
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
      setImageCopyUnsupported(false);
      setCopiedImage(true);
      setTimeout(() => setCopiedImage(false), 2200);
    } catch {
      setImageCopyUnsupported(true);
    }
  }, [activeSchoolName, footerHeadline, footerSubline, qrDataUrl, subtitle, title]);

  const handleCopyUrl = useCallback(async () => {
    const ok = await copyTextToClipboard(url);
    if (ok) {
      setCopiedUrl(true);
      setTimeout(() => setCopiedUrl(false), 2000);
    }
  }, [url]);

  return (
    <div
      className={`rounded-2xl border border-slate-200 bg-white ${
        compact ? 'p-4' : 'p-4 sm:p-5'
      } flex flex-col sm:flex-row items-center gap-5`}
    >
      <div className="shrink-0 bg-slate-50 p-2 rounded-xl border border-slate-200 flex flex-col items-center">
        {qrError ? (
          <div className="w-36 h-36 flex items-center justify-center text-xs text-rose-600 text-center px-2">
            មិនអាចបង្កើត QR បានទេ
          </div>
        ) : !compact && cardPreviewUrl ? (
          <img
            src={cardPreviewUrl}
            alt={`QR Card: ${title}`}
            className="w-48 sm:w-52 h-auto object-contain block rounded-lg bg-white"
          />
        ) : qrDataUrl ? (
          <img
            src={qrDataUrl}
            alt={`QR Code: ${title}`}
            className={`${compact ? 'w-32 h-32' : 'w-40 h-40'} object-contain block rounded-lg bg-white p-1`}
          />
        ) : (
          <div
            className={`${
              compact ? 'w-32 h-32' : 'w-44 h-52'
            } bg-slate-100 animate-pulse rounded-lg`}
          />
        )}
      </div>

      <div className="flex-1 min-w-0 space-y-3 text-center sm:text-left">
        <div className="space-y-1">
          <div className="text-[11px] font-medium text-slate-500 font-khmer leading-normal">
            {activeSchoolName}
          </div>
          <div className="inline-flex items-center justify-center sm:justify-start gap-2 font-khmer-heading text-sm sm:text-[15px] font-bold text-[#102454] leading-[1.6]">
            <QrCode className="w-4 h-4 text-[#142B63] shrink-0" />
            <span>{title}</span>
          </div>
          {subtitle && (
            <p className="font-khmer text-xs sm:text-[13px] text-slate-600 leading-[1.7]">
              {subtitle}
            </p>
          )}
        </div>

        <div className="flex flex-wrap items-center justify-center sm:justify-start gap-2">
          <button
            type="button"
            disabled={!qrDataUrl}
            onClick={() => void handleDownloadPng()}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5 text-[#FDE68A]" />
            ទាញយករូប QR (PNG)
          </button>

          <button
            type="button"
            disabled={!qrDataUrl}
            onClick={() => void handleCopyQrImage()}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            {copiedImage ? (
              <>
                <Check className="w-3.5 h-3.5 text-emerald-600" />
                បានចម្លងរូប QR
              </>
            ) : (
              <>
                <ImageIcon className="w-3.5 h-3.5 text-[#142B63]" />
                ចម្លងរូប QR
              </>
            )}
          </button>

          <button
            type="button"
            onClick={() => void handleCopyUrl()}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            {copiedUrl ? (
              <>
                <Check className="w-3.5 h-3.5 text-emerald-600" />
                បានចម្លងលីង
              </>
            ) : (
              <>
                <Copy className="w-3.5 h-3.5" />
                ចម្លងលីង
              </>
            )}
          </button>
        </div>

        {imageCopyUnsupported && (
          <p className="text-[11px] text-amber-800 leading-relaxed">
            កម្មវិធីរុករកនេះមិនអនុញ្ញាតឱ្យចម្លងរូបភាពផ្ទាល់ទេ — សូមចុច «ទាញយករូប QR (PNG)» ដើម្បីផ្ញើចូល Telegram ជំនួសវិញ។
          </p>
        )}
      </div>
    </div>
  );
}

interface TeacherQrModalProps {
  open: boolean;
  url: string;
  schoolName?: string;
  title: string;
  subtitle?: string;
  footerHeadline?: string;
  footerSubline?: string;
  fileName?: string;
  onClose: () => void;
}

export function TeacherQrModal({
  open,
  url,
  schoolName = DEFAULT_SCHOOL_NAME,
  title,
  subtitle = 'ស្កេន QR Code នេះដើម្បីបើកតារាងបញ្ចូលពិន្ទុដោយស្វ័យប្រវត្តិ',
  footerHeadline,
  footerSubline,
  fileName = 'Teacher-QR.png',
  onClose,
}: TeacherQrModalProps) {
  const activeSchoolName = schoolName.trim() || DEFAULT_SCHOOL_NAME;

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose, open]);

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 backdrop-blur-[2px] p-4 overflow-y-auto"
      role="dialog"
      aria-modal="true"
      aria-labelledby="teacher-qr-modal-title"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-2xl max-w-xl w-full p-5 sm:p-6 space-y-4 shadow-2xl my-auto"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-3">
          <div className="space-y-1 min-w-0">
            <p className="text-xs font-medium text-slate-500 font-khmer">{activeSchoolName}</p>
            <h3
              id="teacher-qr-modal-title"
              className="font-khmer-heading text-base font-bold text-[#102454] leading-[1.55]"
            >
              {title}
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-lg hover:bg-slate-100 cursor-pointer shrink-0"
            aria-label="បិទ"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <TeacherQrCard
          url={url}
          schoolName={activeSchoolName}
          title={title}
          subtitle={subtitle}
          footerHeadline={footerHeadline}
          footerSubline={footerSubline}
          fileName={fileName}
        />

        <div className="space-y-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-slate-600">តំណលីងភ្ជាប់ក្នុង QR Code៖</span>
            <a
              href={
                isAiStudioPreviewUrl(url) &&
                typeof window !== 'undefined' &&
                window.location.hostname.startsWith('ais-dev-')
                  ? url.replace(/^https:\/\/ais-pre-[^/]+/, window.location.origin)
                  : url
              }
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 text-xs font-semibold text-[#142B63] hover:underline whitespace-nowrap"
            >
              <ExternalLink className="w-3 h-3" />
              សាកល្បងបើកលីង
            </a>
          </div>
          <input
            type="text"
            readOnly
            value={url}
            onFocus={(e) => e.currentTarget.select()}
            className="w-full h-9 px-3 text-xs font-mono bg-slate-50 border border-slate-200 rounded-lg text-slate-600"
          />
        </div>
      </div>
    </div>
  );
}
