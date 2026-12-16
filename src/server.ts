import cors from '@fastify/cors';
import rateLimit from '@fastify/rate-limit';
import Fastify from 'fastify';

import { authorize } from './auth.js';
import { restoreDocxFonts } from './docx-fonts.js';
import { closeBrowser, warmUpBrowser } from './browser.js';
import { config } from './config.js';
import { compressPdf, convertPdfToOffice, startIlovepdfTask } from './ilovepdf.js';
import type { IlovepdfTask, OfficeFormat } from './ilovepdf.js';
import { HttpError } from './errors.js';
import { logger } from './logger.js';
import { renderDocumentHtml, renderDocumentPdf } from './render.js';
import { renderDocumentPreview } from './preview.js';
import { renderNativeDocx } from './docx-native/index.js';
import { renderNativePptx } from './pptx-native/index.js';
import { finalizePdfDownload } from './pdf-download.js';
import { cancelDownload, isInternalCall, registerDownload } from './downloads.js';
import { serviceClient } from './supabase.js';

const app = Fastify({
  loggerInstance: logger,
  bodyLimit: 1 * 1024 * 1024,
  trustProxy: true,
});

await app.register(cors, {
  origin: true,
  methods: ['GET', 'POST', 'OPTIONS'],
  allowedHeaders: ['Content-Type', 'Authorization', 'x-api-key'],
  exposedHeaders: ['Content-Disposition'],
});

await app.register(rateLimit, {
  max: 30,
  timeWindow: '1 minute',
  keyGenerator: (req) => {
    const apiKey = req.headers['x-api-key'];
    if (typeof apiKey === 'string' && apiKey.length > 0) return `key:${apiKey}`;
    const auth = req.headers['authorization'];
    if (typeof auth === 'string' && auth.length > 0) return `jwt:${auth.slice(-24)}`;
    return `ip:${req.ip}`;
  },
});

app.setErrorHandler((err, req, reply) => {
  if (err instanceof HttpError) {
    reply.code(err.statusCode).send({ error: err.code, message: err.message });
    return;
  }
  req.log.error({ err }, 'Unhandled error');
  reply.code(500).send({ error: 'internal', message: 'Internal server error' });
});

app.get('/health', async () => ({ ok: true, version: '0.1.0' }));

/** source: rótulo de quem pediu ('mcp'); só aparece no registro de downloads. */
type PdfBody = { documentId?: unknown; source?: unknown };

// Sanitiza só caracteres reservados de filesystem (preserva acentos, parênteses, etc).
const cleanTitle = (raw: string | undefined): string => {
  return (
    (raw || 'documento')
      // eslint-disable-next-line no-control-regex
      .replace(/[/\\:*?"<>|\x00-\x1F]/g, '')
      .replace(/\s+/g, ' ')
      .trim() || 'documento'
  );
};

const dispositionFor = (clean: string, ext: 'pdf' | 'docx' | 'pptx' | 'html'): string => {
  // ASCII fallback pra clientes que não entendem RFC 5987 (é raro hoje, mas seguro).
  const asciiFallback = clean.replace(/[^\x20-\x7E]/g, '_');
  const encodedUtf8 = encodeURIComponent(clean);
  return `attachment; filename="${asciiFallback}.${ext}"; filename*=UTF-8''${encodedUtf8}.${ext}`;
};

/**
 * Comprime o PDF, mas NUNCA piora e NUNCA quebra o download: se o ilovepdf
 * falhar, expirar, ou devolver um arquivo maior/vazio, entrega o original.
 * (Compressão que aumenta o arquivo é real — acontece em PDF só-texto, onde
 * não há imagem pra reamostrar e o reencode adiciona overhead.)
 */
const compressOrOriginal = async (
  pdf: Buffer,
  documentId: string,
  title: string,
  preCreatedTask?: IlovepdfTask,
): Promise<Buffer> => {
  const t0 = Date.now();
  try {
    const compressed = await compressPdf(pdf, documentId, title, preCreatedTask);
    const elapsedMs = Date.now() - t0;
    if (compressed.length === 0 || compressed.length >= pdf.length) {
      logger.info(
        { documentId, elapsedMs, originalBytes: pdf.length, compressedBytes: compressed.length },
        'PDF compression not worth it — sending original',
      );
      return pdf;
    }
    logger.info(
      {
        documentId,
        elapsedMs,
        originalBytes: pdf.length,
        compressedBytes: compressed.length,
        savedPct: Math.round((1 - compressed.length / pdf.length) * 100),
      },
      'PDF compressed',
    );
    return compressed;
  } catch (err) {
    logger.warn({ documentId, elapsedMs: Date.now() - t0, err }, 'PDF compression failed — sending original');
    return pdf;
  }
};

app.post<{ Body: PdfBody }>('/pdf', async (req, reply) => {
  const { documentId } = req.body ?? {};
  if (typeof documentId !== 'string' || documentId.length < 8) {
    reply.code(400).send({ error: 'bad_request', message: 'documentId is required' });
    return;
  }
  const authorization = req.headers['authorization'];
  const apiKeyHeader = req.headers['x-api-key'];
  const apiKey = Array.isArray(apiKeyHeader) ? apiKeyHeader[0] : apiKeyHeader;

  const authed = await authorize({
    documentId,
    authorization: typeof authorization === 'string' ? authorization : undefined,
    apiKey: typeof apiKey === 'string' ? apiKey : undefined,
  });

  const downloadId = isInternalCall(req.headers['x-lex-internal'])
    ? null
    : await registerDownload(authed, 'pdf', req.body?.source);

  let delivered: Buffer;
  let clean: string;
  try {
    // Abre a task de compressão em paralelo com o render — o start do ilovepdf
    // custa ~800ms e não depende do PDF. Se falhar, o compress cria a dele.
    const [{ buffer, title }, compressTask] = await Promise.all([
      renderDocumentPdf({ documentId: authed.documentId, workspaceId: authed.workspaceId }),
      startIlovepdfTask('compress').catch(() => undefined),
    ]);

    clean = cleanTitle(title);
    const compressed = await compressOrOriginal(buffer, authed.documentId, clean, compressTask);
    delivered = await finalizePdfDownload(compressed, documentId);
  } catch (err) {
    await cancelDownload(downloadId); // arquivo que não saiu não conta
    throw err;
  }

  if (downloadId) reply.header('X-Download-Id', downloadId);
  reply
    .code(200)
    .header('Content-Type', 'application/pdf')
    .header('Content-Disposition', dispositionFor(clean, 'pdf'))
    .header('Cache-Control', 'no-store')
    .send(delivered);
});

// docx (Word) e pptx (PowerPoint): nativo (src/docx-native, src/pptx-native) com o iLovePDF de reserva.
const OFFICE_CONTENT_TYPE: Record<OfficeFormat, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

/**
 * Troca as fontes substitutas do iLovePDF pelas reais e as embute. Best-effort:
 * qualquer falha — ou demora além de DOCX_FONTS_BUDGET_MS — entrega o docx do
 * iLovePDF como veio; o download nunca depende desta etapa. Normal: ~1s.
 */
const DOCX_FONTS_BUDGET_MS = 20_000;

/**
 * Tempo máximo do Word/PowerPoint nativo antes de cair no iLovePDF. Até ler o
 * layout: a base. Lido o layout (sabe-se o número de páginas), o prazo passa a
 * ser contado dali: o tempo por página, até o teto — nunca menos que o que
 * ainda restava. Com o prazo fixo de 90s, documento de 100+ páginas (~1 min
 * num Mac, ~2× isso no Railway) caía sempre no iLovePDF, sem o padrão da Lex.
 */
const envMs = (name: string, fallback: number): number => {
  const value = Number(process.env[name]);
  return Number.isFinite(value) && value > 0 ? value : fallback;
};
const OFFICE_NATIVE_BUDGET_MS = envMs('OFFICE_NATIVE_BUDGET_MS', envMs('DOCX_NATIVE_BUDGET_MS', 90_000));
const OFFICE_NATIVE_MS_PER_PAGE = envMs('OFFICE_NATIVE_MS_PER_PAGE', 1_500);
// Teto abaixo dos 5 min em que a borda do Railway corta a conexão (499 nos
// logs de rede): passar disso só gasta CPU para um arquivo que ninguém recebe.
const OFFICE_NATIVE_MAX_BUDGET_MS = envMs('OFFICE_NATIVE_MAX_BUDGET_MS', 270_000);

const withRealFonts = async (docx: Buffer, pdf: Buffer, documentId: string): Promise<Buffer> => {
  const t0 = Date.now();
  let timer: NodeJS.Timeout | undefined;
  try {
    const { docx: fixed, report } = await Promise.race([
      restoreDocxFonts(docx, pdf, `${config.renderBaseUrl}/word-fonts/`),
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(new Error('docx fonts timed out')), DOCX_FONTS_BUDGET_MS);
      }),
    ]);
    logger.info({ documentId, elapsedMs: Date.now() - t0, bytes: fixed.length, ...report }, 'docx fonts restored');
    return fixed;
  } catch (err) {
    logger.warn({ documentId, err, elapsedMs: Date.now() - t0 }, 'docx fonts: kept iLovePDF output');
    return docx;
  } finally {
    clearTimeout(timer);
  }
};

const handleOfficeExport = async (
  format: OfficeFormat,
  req: import('fastify').FastifyRequest<{ Body: PdfBody }>,
  reply: import('fastify').FastifyReply,
): Promise<void> => {
  const { documentId } = req.body ?? {};
  if (typeof documentId !== 'string' || documentId.length < 8) {
    reply.code(400).send({ error: 'bad_request', message: 'documentId is required' });
    return;
  }
  const authorization = req.headers['authorization'];
  const apiKeyHeader = req.headers['x-api-key'];
  const apiKey = Array.isArray(apiKeyHeader) ? apiKeyHeader[0] : apiKeyHeader;

  const authed = await authorize({
    documentId,
    authorization: typeof authorization === 'string' ? authorization : undefined,
    apiKey: typeof apiKey === 'string' ? apiKey : undefined,
  });

  const downloadId = isInternalCall(req.headers['x-lex-internal'])
    ? null
    : await registerDownload(authed, format, req.body?.source);
  // Quem chama do servidor (MCP) usa o id para desfazer o registro se não
  // conseguir entregar o arquivo adiante.
  if (downloadId) reply.header('X-Download-Id', downloadId);
  try {
    await sendOfficeFile(format, authed, reply);
  } catch (err) {
    await cancelDownload(downloadId); // arquivo que não saiu não conta
    throw err;
  }
};

const sendOfficeFile = async (
  format: OfficeFormat,
  authed: import('./auth.js').AuthedRequest,
  reply: import('fastify').FastifyReply,
): Promise<void> => {
  // Word e PowerPoint nativos (padrão): montados do layout do Studio. Qualquer
  // falha cai na conversão do iLovePDF abaixo — o download nunca fica sem arquivo.
  if ((format === 'docx' ? config.docxEngine : config.pptxEngine) === 'native') {
    const t0 = Date.now();
    let pages: number | undefined;
    let deadline = t0 + OFFICE_NATIVE_BUDGET_MS;
    try {
      // Limite de tempo: passou disso, entrega o iLovePDF em vez de deixar o
      // usuário esperando (o nativo é cancelado).
      let timer: NodeJS.Timeout | undefined;
      let fail: (err: Error) => void = () => undefined;
      const abort = new AbortController();
      const arm = () => {
        clearTimeout(timer);
        timer = setTimeout(() => {
          abort.abort(); // fecha a página do nativo: ele para em vez de seguir disputando o Chromium
          fail(new Error(`${format} native timed out after ${Date.now() - t0}ms (${pages ?? '?'} pages)`));
        }, Math.max(0, deadline - Date.now()));
      };
      const render = format === 'docx' ? renderNativeDocx : renderNativePptx;
      const { buffer, title } = await Promise.race([
        render({
          documentId: authed.documentId,
          workspaceId: authed.workspaceId,
          appUrl: config.renderBaseUrl,
          signal: abort.signal,
          onLayout: (count) => {
            pages = count;
            const sized = Date.now() + Math.min(OFFICE_NATIVE_MAX_BUDGET_MS, count * OFFICE_NATIVE_MS_PER_PAGE);
            if (sized > deadline && !abort.signal.aborted) {
              deadline = sized;
              arm();
            }
          },
        }),
        new Promise<never>((_, reject) => {
          fail = reject;
          arm();
        }),
      ]).finally(() => clearTimeout(timer));
      logger.info({ documentId: authed.documentId, elapsedMs: Date.now() - t0, bytes: buffer.length, pages, budgetMs: deadline - t0 }, `${format} native`);
      const clean = cleanTitle(title);
      reply
        .code(200)
        .header('Content-Type', OFFICE_CONTENT_TYPE[format])
        .header('Content-Disposition', dispositionFor(clean, format))
        .header('Cache-Control', 'no-store')
        .send(buffer);
      return;
    } catch (err) {
      logger.warn({ documentId: authed.documentId, err, elapsedMs: Date.now() - t0, pages, budgetMs: deadline - t0 }, `${format} native failed — falling back to iLovePDF`);
    }
  }

  // Start the ilovepdf task concurrently with PDF rendering to save ~800ms.
  const [{ buffer: pdfBuffer, title }, ilovepdfTask] = await Promise.all([
    renderDocumentPdf({ documentId: authed.documentId, workspaceId: authed.workspaceId }),
    startIlovepdfTask('pdfoffice'),
  ]);
  const clean = cleanTitle(title);
  const converted = await convertPdfToOffice(pdfBuffer, authed.documentId, clean, format, ilovepdfTask);
  const officeBuffer = format === 'docx' ? await withRealFonts(converted, pdfBuffer, authed.documentId) : converted;

  reply
    .code(200)
    .header('Content-Type', OFFICE_CONTENT_TYPE[format])
    .header('Content-Disposition', dispositionFor(clean, format))
    .header('Cache-Control', 'no-store')
    .send(officeBuffer);
};

app.post<{ Body: PdfBody }>('/docx', (req, reply) => handleOfficeExport('docx', req, reply));
app.post<{ Body: PdfBody }>('/pptx', (req, reply) => handleOfficeExport('pptx', req, reply));

// ---------------------------------------------------------------------------
// /html — arquivo .html autocontido (MCP do Studio)
// ---------------------------------------------------------------------------
// No editor o HTML nasce na própria aba (exportHtml.ts) e registra o download
// por /api/downloads. Quem não tem aba aberta (MCP) cai aqui: mesma
// autorização e mesmo registro/limite do /pdf.
app.post<{ Body: PdfBody }>('/html', async (req, reply) => {
  const { documentId } = req.body ?? {};
  if (typeof documentId !== 'string' || documentId.length < 8) {
    reply.code(400).send({ error: 'bad_request', message: 'documentId is required' });
    return;
  }
  const authorization = req.headers['authorization'];
  const apiKeyHeader = req.headers['x-api-key'];
  const apiKey = Array.isArray(apiKeyHeader) ? apiKeyHeader[0] : apiKeyHeader;

  const authed = await authorize({
    documentId,
    authorization: typeof authorization === 'string' ? authorization : undefined,
    apiKey: typeof apiKey === 'string' ? apiKey : undefined,
  });

  const downloadId = isInternalCall(req.headers['x-lex-internal'])
    ? null
    : await registerDownload(authed, 'html', req.body?.source);

  let html: string;
  let clean: string;
  try {
    const rendered = await renderDocumentHtml({ documentId: authed.documentId, workspaceId: authed.workspaceId });
    html = rendered.html;
    clean = cleanTitle(rendered.title);
  } catch (err) {
    await cancelDownload(downloadId); // arquivo que não saiu não conta
    throw err;
  }

  if (downloadId) reply.header('X-Download-Id', downloadId);
  reply
    .code(200)
    .header('Content-Type', 'text/html; charset=utf-8')
    .header('Content-Disposition', dispositionFor(clean, 'html'))
    .header('Cache-Control', 'no-store')
    .send(html);
});

// ---------------------------------------------------------------------------
// /preview — fotos das páginas + raio-x da paginação (MCP do Studio)
// ---------------------------------------------------------------------------
// Mesma autorização do /pdf. Resposta em JSON (imagens em base64): quem chama
// é o servidor do Studio, que repassa as imagens pra IA conectada.
type PreviewBody = { documentId?: unknown; pages?: unknown; scale?: unknown };

app.post<{ Body: PreviewBody }>('/preview', async (req, reply) => {
  const { documentId, pages, scale } = req.body ?? {};
  if (typeof documentId !== 'string' || documentId.length < 8) {
    reply.code(400).send({ error: 'bad_request', message: 'documentId is required' });
    return;
  }
  const authorization = req.headers['authorization'];
  const apiKeyHeader = req.headers['x-api-key'];
  const apiKey = Array.isArray(apiKeyHeader) ? apiKeyHeader[0] : apiKeyHeader;
  const authed = await authorize({
    documentId,
    authorization: typeof authorization === 'string' ? authorization : undefined,
    apiKey: typeof apiKey === 'string' ? apiKey : undefined,
  });

  const wanted = Array.isArray(pages) ? pages.filter((p): p is number => Number.isInteger(p)) : [];
  const s = typeof scale === 'number' && scale >= 0.3 && scale <= 2 ? scale : 0.8;
  const result = await renderDocumentPreview({
    documentId: authed.documentId,
    workspaceId: authed.workspaceId,
    pages: wanted,
    scale: s,
  });
  reply.code(200).header('Cache-Control', 'no-store').send(result);
});

// ---------------------------------------------------------------------------
// /compress-attachment — comprime um PDF que o chat da IA já subiu no bucket
// ---------------------------------------------------------------------------
// Motivação: PDF até 16 MB vai NATIVO pro modelo (ele VÊ o layout das páginas);
// acima disso a rota de chat cai pra extração de texto e o resultado piora
// muito em deck exportado do Canva. Comprimir traz o arquivo de volta pra
// dentro da faixa nativa.
//
// O arquivo trafega service ↔ Supabase (o body aqui é só JSON), então o
// bodyLimit de 1 MB do Fastify não atrapalha nem em anexo de 50 MB.
//
// O client é quem apaga o original depois de trocar a referência — assim uma
// resposta perdida nunca deixa o chat apontando pra um arquivo que já sumiu.
// ---------------------------------------------------------------------------

const SOURCES_BUCKET = 'ai-design-sources';

type CompressAttachmentBody = { documentId?: unknown; path?: unknown };

app.post<{ Body: CompressAttachmentBody }>('/compress-attachment', async (req, reply) => {
  const { documentId, path } = req.body ?? {};
  if (typeof documentId !== 'string' || documentId.length < 8) {
    reply.code(400).send({ error: 'bad_request', message: 'documentId is required' });
    return;
  }
  if (typeof path !== 'string' || !path.endsWith('.pdf') || path.includes('..')) {
    reply.code(400).send({ error: 'bad_request', message: 'path must be a .pdf inside the bucket' });
    return;
  }
  const authorization = req.headers['authorization'];
  const apiKeyHeader = req.headers['x-api-key'];
  const apiKey = Array.isArray(apiKeyHeader) ? apiKeyHeader[0] : apiKeyHeader;

  const authed = await authorize({
    documentId,
    authorization: typeof authorization === 'string' ? authorization : undefined,
    apiKey: typeof apiKey === 'string' ? apiKey : undefined,
  });

  // O download abaixo usa a SECRET_KEY (bypassa RLS), então a checagem de
  // workspace tem que ser explícita: o path do bucket começa com o workspace
  // id, e ele precisa bater com o workspace do documento autorizado.
  if (!path.startsWith(`${authed.workspaceId}/`)) {
    reply.code(403).send({ error: 'forbidden', message: 'path does not belong to this workspace' });
    return;
  }

  const storage = serviceClient().storage.from(SOURCES_BUCKET);
  const { data: file, error: downloadErr } = await storage.download(path);
  if (downloadErr || !file) {
    reply.code(404).send({ error: 'not_found', message: 'attachment not found' });
    return;
  }
  const original = Buffer.from(await file.arrayBuffer());

  let compressed: Buffer;
  try {
    compressed = await compressPdf(original, authed.documentId, 'anexo');
  } catch (err) {
    req.log.warn({ documentId, err }, 'attachment compression failed');
    reply.code(200).send({ path, bytes: original.length, originalBytes: original.length, compressed: false });
    return;
  }
  if (compressed.length === 0 || compressed.length >= original.length) {
    reply.code(200).send({ path, bytes: original.length, originalBytes: original.length, compressed: false });
    return;
  }

  const compressedPath = path.replace(/\.pdf$/, '-compressed.pdf');
  const { error: uploadErr } = await storage.upload(compressedPath, compressed, {
    contentType: 'application/pdf',
    upsert: true,
  });
  if (uploadErr) {
    req.log.warn({ documentId, msg: uploadErr.message }, 'compressed attachment upload failed');
    reply.code(200).send({ path, bytes: original.length, originalBytes: original.length, compressed: false });
    return;
  }

  req.log.info(
    { documentId, originalBytes: original.length, compressedBytes: compressed.length },
    'attachment compressed',
  );
  reply.code(200).send({
    path: compressedPath,
    bytes: compressed.length,
    originalBytes: original.length,
    compressed: true,
  });
});

const start = async (): Promise<void> => {
  try {
    await app.listen({ port: config.port, host: '0.0.0.0' });
    void warmUpBrowser();
  } catch (err) {
    logger.error({ err }, 'Failed to start server');
    process.exit(1);
  }
};

const shutdown = async (signal: string): Promise<void> => {
  logger.info({ signal }, 'Shutting down');
  try {
    await app.close();
    await closeBrowser();
  } catch (err) {
    logger.error({ err }, 'Error during shutdown');
  } finally {
    process.exit(0);
  }
};

process.on('SIGINT', () => void shutdown('SIGINT'));
process.on('SIGTERM', () => void shutdown('SIGTERM'));

void start();
