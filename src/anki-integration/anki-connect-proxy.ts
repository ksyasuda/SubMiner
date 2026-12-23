import http, { IncomingMessage, ServerResponse } from 'node:http';
import axios, { AxiosInstance } from 'axios';
import type { PluginMiningProvenance } from '../plugin-api';

interface StartProxyOptions {
  host: string;
  port: number;
  upstreamUrl: string;
}

interface AnkiConnectEnvelope {
  result: unknown;
  error: unknown;
}

export interface AnkiConnectProxyServerDeps {
  captureMiningProvenance?: () => PluginMiningProvenance | null;
  onNotesAdded?: (noteIds: number[], provenance: PluginMiningProvenance | null) => void;
  shouldAutoUpdateNewCards: () => boolean;
  /** `mediaOnly` marks an existing note that the dictionary overwrote. */
  processNewCard: (noteId: number, options?: { mediaOnly?: boolean }) => Promise<void>;
  recordCardsAdded?: (count: number, noteIds: number[]) => void;
  /** Called once SubMiner is done with an added note: after enrichment, or right away when it is off. */
  onCardsReady?: (noteIds: number[]) => void;
  trackAddedDuplicateNoteIds?: (noteId: number, duplicateNoteIds: number[]) => void;
  logInfo: (message: string, ...args: unknown[]) => void;
  logWarn: (message: string, ...args: unknown[]) => void;
  logError: (message: string, ...args: unknown[]) => void;
  notifyUnavailable?: (message: string) => void;
}

// Room for several base64 screenshots and clips in one `multi` request.
const DEFAULT_MAX_REQUEST_BYTES = 64 * 1024 * 1024;

const EXTENSION_ORIGIN = /^(?:chrome|moz|safari-web)-extension:\/\/[^/]+$/;
const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1', '[::1]']);

class RequestTooLargeError extends Error {}

/**
 * Whether a browser page with this Origin may use the proxy: dictionary extensions and pages
 * served from this computer, as in AnkiConnect's defaults. Forwarded requests carry no Origin,
 * so AnkiConnect cannot check it. Sandboxed and file:// pages send "null", which any website can
 * produce, so it is rejected.
 */
function isTrustedOrigin(origin: string): boolean {
  if (EXTENSION_ORIGIN.test(origin)) return true;
  try {
    const { protocol, hostname } = new URL(origin);
    return (protocol === 'http:' || protocol === 'https:') && LOOPBACK_HOSTS.has(hostname);
  } catch {
    return false;
  }
}

export class AnkiConnectProxyServer {
  private server: http.Server | null = null;
  private client: AxiosInstance;
  private pendingNoteIds: number[] = [];
  private pendingNoteIdSet = new Set<number>();
  private overwrittenNoteIds = new Set<number>();
  private inFlightNoteIds = new Set<number>();
  private processingQueue = false;
  private readyPromise: Promise<void> | null = null;
  private resolveReady: (() => void) | null = null;
  private rejectReady: ((error: Error) => void) | null = null;

  constructor(
    private readonly deps: AnkiConnectProxyServerDeps,
    private readonly maxRequestBytes = DEFAULT_MAX_REQUEST_BYTES,
  ) {
    this.client = axios.create({
      timeout: 15000,
      validateStatus: () => true,
      responseType: 'arraybuffer',
    });
  }

  get isRunning(): boolean {
    return this.server !== null;
  }

  waitUntilReady(): Promise<void> {
    if (!this.server || this.server.listening) {
      return Promise.resolve();
    }
    return this.readyPromise ?? Promise.resolve();
  }

  start(options: StartProxyOptions): void {
    this.stop();

    if (this.isSelfReferentialProxy(options)) {
      this.deps.logError(
        '[anki-proxy] Proxy upstream points to proxy host/port; refusing to start to avoid loop.',
      );
      return;
    }

    this.readyPromise = new Promise<void>((resolve, reject) => {
      this.resolveReady = resolve;
      this.rejectReady = reject;
    });

    this.server = http.createServer((req, res) => {
      this.handleRequest(req, res, options.upstreamUrl).catch((error) =>
        this.handleRequestFailure(req, res, error as Error),
      );
    });

    const server = this.server;
    this.server.on('error', (error) => {
      if ((error as NodeJS.ErrnoException).code === 'EADDRINUSE') {
        this.resolveReady?.();
        this.resolveReady = null;
        this.rejectReady = null;
        if (this.server === server) {
          this.server = null;
        }
        this.deps.logWarn(
          `[anki-proxy] Local proxy unavailable because http://${options.host}:${options.port} is already in use; continuing without it. Change ankiConnect.proxy.port or stop the process using that address.`,
        );
        this.deps.notifyUnavailable?.(
          `AnkiConnect proxy unavailable because http://${options.host}:${options.port} is already in use. Change ankiConnect.proxy.port or stop the process using that address.`,
        );
        return;
      }
      this.rejectReady?.(error as Error);
      this.resolveReady = null;
      this.rejectReady = null;
      this.deps.logError('[anki-proxy] Server error:', (error as Error).message);
    });

    this.server.listen(options.port, options.host, () => {
      this.resolveReady?.();
      this.resolveReady = null;
      this.rejectReady = null;
      this.deps.logInfo(
        `[anki-proxy] Listening on http://${options.host}:${options.port} -> ${options.upstreamUrl}`,
      );
    });
  }

  stop(): void {
    if (this.server) {
      this.server.close();
      this.server = null;
      this.deps.logInfo('[anki-proxy] Stopped');
    }
    this.rejectReady?.(new Error('AnkiConnect proxy stopped before becoming ready'));
    this.readyPromise = null;
    this.resolveReady = null;
    this.rejectReady = null;
    this.pendingNoteIds = [];
    this.pendingNoteIdSet.clear();
    this.overwrittenNoteIds.clear();
    this.inFlightNoteIds.clear();
    this.processingQueue = false;
  }

  private isSelfReferentialProxy(options: StartProxyOptions): boolean {
    try {
      const upstream = new URL(options.upstreamUrl);
      const normalizedUpstreamHost = upstream.hostname.toLowerCase();
      const normalizedBindHost = options.host.toLowerCase();
      const upstreamPort =
        upstream.port.length > 0
          ? Number(upstream.port)
          : upstream.protocol === 'https:'
            ? 443
            : 80;
      const hostMatches =
        normalizedUpstreamHost === normalizedBindHost ||
        (normalizedUpstreamHost === 'localhost' && normalizedBindHost === '127.0.0.1') ||
        (normalizedUpstreamHost === '127.0.0.1' && normalizedBindHost === 'localhost');
      return hostMatches && upstreamPort === options.port;
    } catch {
      return false;
    }
  }

  private async handleRequest(
    req: IncomingMessage,
    res: ServerResponse<IncomingMessage>,
    upstreamUrl: string,
  ): Promise<void> {
    const origin = req.headers.origin;
    if (origin !== undefined && !isTrustedOrigin(origin)) {
      this.deps.logWarn(`[anki-proxy] Blocked a request from ${origin}`);
      res.statusCode = 403;
      res.end('Forbidden');
      return;
    }
    this.setCorsHeaders(res, origin);

    if (req.method === 'OPTIONS') {
      res.statusCode = 204;
      res.end();
      return;
    }

    if (!req.method || (req.method !== 'GET' && req.method !== 'POST')) {
      res.statusCode = 405;
      res.end('Method Not Allowed');
      return;
    }

    const targetUrl = new URL(req.url || '/', upstreamUrl);
    if (targetUrl.origin !== new URL(upstreamUrl).origin) {
      // `//other-host/` and absolute request targets would make the proxy fetch another server.
      res.statusCode = 400;
      res.end('Bad Request');
      return;
    }

    let rawBody: Buffer = Buffer.alloc(0);
    if (req.method === 'POST') {
      rawBody = await this.readRequestBody(req);
    }

    let requestJson: Record<string, unknown> | null = null;
    if (req.method === 'POST' && rawBody.length > 0) {
      requestJson = this.tryParseJson(rawBody);
    }

    const forwardedBody =
      req.method === 'POST' ? this.getForwardRequestBody(rawBody, requestJson) : rawBody;
    const contentType =
      typeof req.headers['content-type'] === 'string'
        ? req.headers['content-type']
        : 'application/json';
    const action = requestJson?.action;
    const provenance =
      typeof action === 'string' &&
      ['addNote', 'addNotes', 'multi', 'updateNoteFields'].includes(action)
        ? (this.deps.captureMiningProvenance?.() ?? null)
        : null;
    const upstreamResponse = await this.client.request<ArrayBuffer>({
      url: targetUrl.toString(),
      method: req.method,
      data: req.method === 'POST' ? forwardedBody : undefined,
      headers: {
        'content-type': contentType,
      },
    });

    const responseBody: Buffer = Buffer.isBuffer(upstreamResponse.data)
      ? upstreamResponse.data
      : Buffer.from(new Uint8Array(upstreamResponse.data));
    this.copyUpstreamHeaders(res, upstreamResponse.headers as Record<string, unknown>);
    res.statusCode = upstreamResponse.status;
    res.end(responseBody);

    if (req.method === 'POST') {
      this.maybeEnqueueFromRequest(requestJson, responseBody, provenance);
    }
  }

  private handleRequestFailure(
    req: IncomingMessage,
    res: ServerResponse<IncomingMessage>,
    error: Error,
  ): void {
    const tooLarge = error instanceof RequestTooLargeError;
    this.deps.logWarn(
      tooLarge ? '[anki-proxy] Rejected request:' : '[anki-proxy] Failed to forward request:',
      error.message,
    );
    if (res.headersSent) return;
    if (tooLarge) {
      // The rest of the body is still arriving; answer, then drop the connection.
      res.writeHead(413, { connection: 'close' });
      res.end('Payload Too Large', () => req.destroy());
      return;
    }
    res.statusCode = 502;
    res.end('Bad Gateway');
  }

  private maybeEnqueueFromRequest(
    requestJson: Record<string, unknown> | null,
    responseBody: Buffer,
    provenance: PluginMiningProvenance | null = null,
  ): void {
    if (!requestJson) {
      return;
    }
    const autoUpdate = this.deps.shouldAutoUpdateNewCards();

    const action =
      typeof requestJson.action === 'string'
        ? requestJson.action
        : String(requestJson.action ?? '');
    if (action === 'updateNoteFields') {
      if (!autoUpdate) return;
      const params = requestJson.params;
      if (
        !params ||
        typeof params !== 'object' ||
        !('subminerEnrich' in params) ||
        params.subminerEnrich !== true
      )
        return;
      const note = 'note' in params ? params.note : null;
      if (!note || typeof note !== 'object' || !('id' in note)) return;
      const response = this.tryParseJsonValue(responseBody);
      // AnkiConnect confirms updates with {result:null,error:null}; failures must never enrich.
      if (
        !response ||
        typeof response !== 'object' ||
        !('error' in response) ||
        response.error !== null ||
        !('result' in response) ||
        response.result !== null
      )
        return;
      this.deps.onNotesAdded?.(this.collectSingleResultId(note.id), provenance);
      this.enqueueNotes(this.collectSingleResultId(note.id), true);
      return;
    }
    if (action !== 'addNote' && action !== 'addNotes' && action !== 'multi') {
      return;
    }
    const parsedResponse = this.tryParseJsonValue(responseBody);
    if (parsedResponse === null || parsedResponse === undefined) {
      return;
    }

    const responseResult = this.extractSuccessfulResult(parsedResponse);
    if (responseResult === null) {
      return;
    }

    const noteIds =
      action === 'multi'
        ? this.collectMultiResultIds(requestJson, responseResult)
        : this.collectNoteIdsForAction(action, responseResult);
    const params = requestJson.params;
    if (
      action === 'addNote' &&
      params &&
      typeof params === 'object' &&
      'subminerEnrich' in params &&
      params.subminerEnrich === false
    ) {
      // Stats owns the saved sentence and media; the live mpv context is unrelated.
      if (autoUpdate && noteIds.length > 0) this.deps.recordCardsAdded?.(noteIds.length, noteIds);
      return;
    }
    if (!autoUpdate) {
      // Nothing to enrich, so the added notes are already in their final state.
      this.deps.onNotesAdded?.(noteIds, provenance);
      if (noteIds.length > 0) this.deps.onCardsReady?.(noteIds);
      return;
    }
    this.deps.onNotesAdded?.(noteIds, provenance);
    this.maybeTrackDuplicateNoteIds(requestJson, action, responseResult);
    this.enqueueNotes(noteIds);
  }

  private maybeTrackDuplicateNoteIds(
    requestJson: Record<string, unknown>,
    action: string,
    responseResult: unknown,
  ): void {
    if (action !== 'addNote') {
      return;
    }
    const duplicateNoteIds = this.getRequestDuplicateNoteIds(requestJson);
    if (duplicateNoteIds.length === 0) {
      return;
    }
    const noteId = this.collectSingleResultId(responseResult)[0];
    if (!noteId) {
      return;
    }
    this.deps.trackAddedDuplicateNoteIds?.(noteId, duplicateNoteIds);
  }

  private getForwardRequestBody(
    rawBody: Buffer,
    requestJson: Record<string, unknown> | null,
  ): Buffer {
    if (!requestJson) {
      return rawBody;
    }

    const sanitized = this.sanitizeRequestJson(requestJson);
    if (sanitized === requestJson) {
      return rawBody;
    }

    return Buffer.from(JSON.stringify(sanitized), 'utf8');
  }

  private sanitizeRequestJson(requestJson: Record<string, unknown>): Record<string, unknown> {
    const action =
      typeof requestJson.action === 'string'
        ? requestJson.action
        : String(requestJson.action ?? '');
    if (action !== 'addNote' && action !== 'updateNoteFields') {
      return requestJson;
    }

    const params =
      requestJson.params && typeof requestJson.params === 'object'
        ? (requestJson.params as Record<string, unknown>)
        : null;
    if (
      !params ||
      (!Object.prototype.hasOwnProperty.call(params, 'subminerDuplicateNoteIds') &&
        !Object.prototype.hasOwnProperty.call(params, 'subminerEnrich'))
    ) {
      return requestJson;
    }

    const nextParams = { ...params };
    delete nextParams.subminerDuplicateNoteIds;
    delete nextParams.subminerEnrich;
    return {
      ...requestJson,
      params: nextParams,
    };
  }

  private getRequestDuplicateNoteIds(requestJson: Record<string, unknown>): number[] {
    const params =
      requestJson.params && typeof requestJson.params === 'object'
        ? (requestJson.params as Record<string, unknown>)
        : null;
    const rawNoteIds = Array.isArray(params?.subminerDuplicateNoteIds)
      ? params.subminerDuplicateNoteIds
      : [];
    return [
      ...new Set(
        rawNoteIds.filter((entry): entry is number => {
          return typeof entry === 'number' && Number.isInteger(entry) && entry > 0;
        }),
      ),
    ].sort((left, right) => left - right);
  }

  private collectNoteIdsForAction(action: string, result: unknown): number[] {
    if (action === 'addNote') {
      return this.collectSingleResultId(result);
    }
    if (action === 'addNotes') {
      return this.collectBatchResultIds(result);
    }
    return [];
  }

  private collectMultiResultIds(requestJson: Record<string, unknown>, result: unknown): number[] {
    if (!Array.isArray(result)) {
      return [];
    }
    const params =
      requestJson.params && typeof requestJson.params === 'object'
        ? (requestJson.params as Record<string, unknown>)
        : null;
    const actions = Array.isArray(params?.actions) ? params.actions : [];
    if (actions.length === 0) {
      return [];
    }

    const noteIds: number[] = [];
    const count = Math.min(actions.length, result.length);
    for (let index = 0; index < count; index += 1) {
      const actionEntry = actions[index];
      if (!actionEntry || typeof actionEntry !== 'object') {
        continue;
      }
      const actionName =
        typeof (actionEntry as Record<string, unknown>).action === 'string'
          ? ((actionEntry as Record<string, unknown>).action as string)
          : '';
      const actionResult = this.extractMultiActionResult(result[index]);
      if (actionResult === null) {
        continue;
      }
      noteIds.push(...this.collectNoteIdsForAction(actionName, actionResult));
    }
    return noteIds;
  }

  private extractMultiActionResult(value: unknown): unknown | null {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      return value;
    }

    const envelope = value as Record<string, unknown>;
    if (!Object.prototype.hasOwnProperty.call(envelope, 'result')) {
      return value;
    }

    if (envelope.error !== null && envelope.error !== undefined) {
      return null;
    }

    return envelope.result;
  }

  private collectSingleResultId(value: unknown): number[] {
    if (typeof value === 'number' && Number.isInteger(value) && value > 0) {
      return [value];
    }
    return [];
  }

  private collectBatchResultIds(value: unknown): number[] {
    if (!Array.isArray(value)) {
      return [];
    }
    return value.filter((entry): entry is number => {
      return typeof entry === 'number' && Number.isInteger(entry) && entry > 0;
    });
  }

  private enqueueNotes(noteIds: number[], overwritten = false): void {
    let enqueuedCount = 0;
    const acceptedIds: number[] = [];
    for (const noteId of noteIds) {
      if (this.pendingNoteIdSet.has(noteId) || this.inFlightNoteIds.has(noteId)) {
        continue;
      }
      this.pendingNoteIds.push(noteId);
      this.pendingNoteIdSet.add(noteId);
      if (overwritten) this.overwrittenNoteIds.add(noteId);
      acceptedIds.push(noteId);
      enqueuedCount += 1;
    }

    if (enqueuedCount === 0) {
      return;
    }

    if (!overwritten) this.deps.recordCardsAdded?.(enqueuedCount, acceptedIds);
    this.deps.logInfo(`[anki-proxy] Enqueued ${enqueuedCount} note(s) for enrichment`);
    this.processQueue();
  }

  private processQueue(): void {
    if (this.processingQueue) {
      return;
    }
    this.processingQueue = true;

    void (async () => {
      try {
        while (this.pendingNoteIds.length > 0) {
          const noteId = this.pendingNoteIds.shift();
          if (noteId === undefined) {
            continue;
          }
          this.pendingNoteIdSet.delete(noteId);
          const mediaOnly = this.overwrittenNoteIds.delete(noteId);

          if (!this.deps.shouldAutoUpdateNewCards()) {
            this.deps.onCardsReady?.([noteId]);
            continue;
          }

          this.inFlightNoteIds.add(noteId);
          try {
            await this.deps.processNewCard(noteId, { mediaOnly });
          } catch (error) {
            this.deps.logWarn(
              `[anki-proxy] Failed to auto-enrich note ${noteId}:`,
              (error as Error).message,
            );
          } finally {
            this.inFlightNoteIds.delete(noteId);
            this.deps.onCardsReady?.([noteId]);
          }
        }
      } finally {
        this.processingQueue = false;
        if (this.pendingNoteIds.length > 0) {
          this.processQueue();
        }
      }
    })();
  }

  private readRequestBody(req: IncomingMessage): Promise<Buffer> {
    return new Promise((resolve, reject) => {
      const chunks: Buffer[] = [];
      let size = 0;
      req.on('data', (chunk: Buffer) => {
        size += chunk.length;
        if (size > this.maxRequestBytes) {
          req.pause();
          req.removeAllListeners('data');
          chunks.length = 0;
          reject(new RequestTooLargeError(`body is larger than ${this.maxRequestBytes} bytes`));
          return;
        }
        chunks.push(chunk);
      });
      req.on('end', () => resolve(Buffer.concat(chunks)));
      req.on('error', reject);
      req.on('close', () => reject(new Error('client disconnected before sending the request')));
    });
  }

  private tryParseJson(rawBody: Buffer): Record<string, unknown> | null {
    if (rawBody.length === 0) {
      return null;
    }
    try {
      const parsed = JSON.parse(rawBody.toString('utf8'));
      return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : null;
    } catch {
      return null;
    }
  }

  private tryParseJsonValue(rawBody: Buffer): unknown {
    if (rawBody.length === 0) {
      return null;
    }
    try {
      return JSON.parse(rawBody.toString('utf8'));
    } catch {
      return null;
    }
  }

  private extractSuccessfulResult(value: unknown): unknown | null {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      return value;
    }

    const envelope = value as Partial<AnkiConnectEnvelope>;
    if (!Object.prototype.hasOwnProperty.call(envelope, 'result')) {
      return value;
    }
    if (envelope.error !== null && envelope.error !== undefined) {
      return null;
    }
    return envelope.result;
  }

  private setCorsHeaders(res: ServerResponse<IncomingMessage>, origin: string | undefined): void {
    res.setHeader('Vary', 'Origin');
    if (origin === undefined) return;
    res.setHeader('Access-Control-Allow-Origin', origin);
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
    res.setHeader('Access-Control-Allow-Methods', 'POST, GET, OPTIONS');
  }

  private copyUpstreamHeaders(
    res: ServerResponse<IncomingMessage>,
    headers: Record<string, unknown>,
  ): void {
    for (const [key, value] of Object.entries(headers)) {
      if (value === undefined) {
        continue;
      }
      const name = key.toLowerCase();
      // CORS headers answer the proxy's own Origin check, not AnkiConnect's view of the request.
      if (name === 'content-length' || name === 'vary' || name.startsWith('access-control-')) {
        continue;
      }
      if (Array.isArray(value)) {
        res.setHeader(
          key,
          value.map((entry) => String(entry)),
        );
      } else {
        res.setHeader(key, String(value));
      }
    }
  }
}
