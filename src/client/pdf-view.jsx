// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Native browser PDF previewer (.pdf).
 *
 * Streams `/dsh-fast-office/read?sessionId=...&path=...&inline=1` with
 * `Content-Type: application/pdf` and `Content-Disposition: inline`, giving
 * hardware-accelerated native zoom, search, print, and outline with 0 KB
 * bundle overhead.
 */

import { useEffect, useState } from 'react';
import { ensureSdkReady, resolveHostUrl } from './sdk.js';
import { getLang, subscribeLang, t } from './i18n.js';

function baseName(filePath) {
  const parts = String(filePath || '').split(/[\\/]/);
  return parts[parts.length - 1] || 'document.pdf';
}

export function PdfView({
  ctx,
  mediaUrl,
  path: filePath,
  sourcePath,
  sessionId,
  title: titleProp,
  renderer,
}) {
  const [, setLang] = useState(getLang);
  useEffect(() => subscribeLang(setLang), []);

  const fileName = titleProp || baseName(filePath);
  const targetPath = sourcePath || filePath || '';
  const [pdfUrl, setPdfUrl] = useState('');

  useEffect(() => {
    let cancelled = false;
    (async () => {
      await ensureSdkReady(ctx).catch(() => {});
      if (cancelled) return;
      if (sessionId && targetPath) {
        const params = new URLSearchParams({
          sessionId,
          path: targetPath,
          inline: '1',
        });
        setPdfUrl(resolveHostUrl(ctx, `dsh-fast-office/read?${params.toString()}`));
      } else if (mediaUrl) {
        setPdfUrl(mediaUrl);
      }
      renderer?.loaded?.();
    })();
    return () => {
      cancelled = true;
    };
  }, [ctx, sessionId, targetPath, mediaUrl, renderer]);

  return (
    <div className="dshoo-root">
      <div className="dshoo-toolbar">
        <span className="dshoo-title" title={filePath || fileName}>{fileName}</span>
        <span className="dshoo-badge">{t('pdfPreview')}</span>
        <span className="dshoo-spacer" />
        {pdfUrl ? (
          <>
            <a
              className="dshoo-btn"
              href={pdfUrl}
              target="_blank"
              rel="noopener noreferrer"
            >
              {t('openExternal')}
            </a>
            <a
              className="dshoo-btn"
              href={pdfUrl}
              download={fileName}
            >
              {t('export')}
            </a>
          </>
        ) : null}
      </div>
      <div className="dshoo-stage">
        {pdfUrl ? (
          <iframe
            className="dshfo-pdf-frame"
            src={pdfUrl}
            title={fileName}
          />
        ) : (
          <div className="dshoo-overlay">
            <div className="dshoo-spinner" />
            <div>{t('openingDocument')}</div>
          </div>
        )}
      </div>
    </div>
  );
}
