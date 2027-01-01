import {
  buildCompactSectionContext,
  buildCompactStageContext,
  buildConsolidatedBatchSpec,
  buildConsolidatedStageBatchSpec,
  buildExtractStagePromptAndSchema,
  buildModelConfig,
  buildSynchronizePreviewPromptAndSchema,
  compactPlainRecord,
  evaluateSectionResult,
  executeWithModelFallback,
  extractCompletedTopLevelObjects,
  formatGeminiError,
  getSectionCacheKey,
  hashString,
  isDailyQuotaError,
  isQuotaOrRateError,
  MissingApiKeyError,
  resolveAiClient,
  resolveBranchProposalSource,
  resolveOptionalStageSource,
  runWithConcurrency,
  sanitizeAiMemoText,
  SCRUTINY_SYSTEM_INSTRUCTION,
  scrutinizeSingleSection,
  scrutinizeSingleStageSection,
  sectionResultCache,
  STAGE_SECTIONS_MAP,
  storeSectionCache,
  stripJsonFences,
  SYNTHESIS_CONTEXT_SECTIONS,
  VALID_SCRUTINY_SECTIONS,
  VALID_STAGE_DOCS,
  type IncomingBranchProposalSource,
  type ScrutinySectionKey,
  type StageMemoDocType,
  type StageScrutinySectionKey,
  type SupportedScrutinyModel,
  type WorkerEnv,
} from './geminiCore.ts';

const MAX_JSON_BODY_BYTES = 50 * 1024 * 1024;
const MAX_CACHED_SYNC_RESULTS = 60;
const syncPreviewCache = new Map<string, Record<string, unknown>>();

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
    },
  });
}

class PayloadError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

async function readJsonBody<T>(request: Request): Promise<T> {
  const contentLengthHeader = request.headers.get('content-length');
  if (contentLengthHeader) {
    const contentLength = Number(contentLengthHeader);
    if (Number.isFinite(contentLength) && contentLength > MAX_JSON_BODY_BYTES) {
      throw new PayloadError(
        413,
        'Uploaded document payload exceeds the server request limit. Please reduce file size or page count and retry.'
      );
    }
  }

  const rawText = await request.text();
  if (rawText.length > MAX_JSON_BODY_BYTES) {
    throw new PayloadError(
      413,
      'Uploaded document payload exceeds the server request limit. Please reduce file size or page count and retry.'
    );
  }

  if (!rawText.trim()) {
    return {} as T;
  }

  try {
    return JSON.parse(rawText) as T;
  } catch {
    throw new PayloadError(400, 'Invalid JSON request payload.');
  }
}

function createSseResponse(
  request: Request,
  run: (ctx: {
    writeEvent: (payload: Record<string, unknown>) => void;
    isClosed: () => boolean;
  }) => Promise<void>
): Response {
  const encoder = new TextEncoder();
  let clientClosed = request.signal.aborted;
  let streamClosed = false;

  const onAbort = () => {
    clientClosed = true;
  };
  request.signal.addEventListener('abort', onAbort, { once: true });

  const stream = new ReadableStream<Uint8Array>({
    async start(controller) {
      const safeClose = () => {
        if (streamClosed) return;
        streamClosed = true;
        request.signal.removeEventListener('abort', onAbort);
        try {
          controller.close();
        } catch {
          // Stream already closed or cancelled
        }
      };

      const writeEvent = (payload: Record<string, unknown>) => {
        if (clientClosed || streamClosed) return;
        try {
          controller.enqueue(encoder.encode(`data: ${JSON.stringify(payload)}\n\n`));
        } catch {
          clientClosed = true;
        }
      };

      try {
        await run({
          writeEvent,
          isClosed: () => clientClosed || streamClosed,
        });
      } catch (error) {
        if (!(error instanceof MissingApiKeyError)) {
          console.error('Error during SSE stream:', error);
        }
        const message = formatGeminiError(error, 'Streaming request failed.');
        writeEvent({ type: 'fatal', error: message });
      } finally {
        safeClose();
      }
    },
    cancel() {
      clientClosed = true;
      streamClosed = true;
      request.signal.removeEventListener('abort', onAbort);
    },
  });

  return new Response(stream, {
    status: 200,
    headers: {
      'Content-Type': 'text/event-stream; charset=utf-8',
      'Cache-Control': 'no-cache, no-transform',
      Connection: 'keep-alive',
      'X-Accel-Buffering': 'no',
    },
  });
}

async function handleCacheSource(request: Request): Promise<Response> {
  const body = await readJsonBody<{
    sourceId?: string;
    branchProposalSource?: IncomingBranchProposalSource | null;
  }>(request);

  const resolved = resolveBranchProposalSource(body.sourceId, body.branchProposalSource);
  if (!resolved.ok) {
    return jsonResponse({ error: resolved.error, code: resolved.code }, resolved.status);
  }
  return jsonResponse({ cached: true, sourceId: resolved.source.sourceId });
}

async function handleScrutinizeSection(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    section: ScrutinySectionKey;
    sourceId?: string;
    branchProposalSource?: IncomingBranchProposalSource | null;
    context?: Record<string, unknown>;
    bypassCache?: boolean;
  }>(request);

  if (!body.section || !VALID_SCRUTINY_SECTIONS.has(body.section)) {
    return jsonResponse({ error: 'Invalid or missing section key.' }, 400);
  }

  const resolved = resolveBranchProposalSource(body.sourceId, body.branchProposalSource);
  if (!resolved.ok) {
    return jsonResponse({ error: resolved.error, code: resolved.code }, resolved.status);
  }

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }

  try {
    const { result, insufficient, insufficientReason } = await scrutinizeSingleSection(
      aiClient.ai,
      body.section,
      resolved.source,
      body.context,
      undefined,
      Boolean(body.bypassCache)
    );
    return jsonResponse({
      result,
      insufficient,
      insufficientReason,
      sourceId: resolved.source.sourceId,
    });
  } catch (error) {
    if (!(error instanceof MissingApiKeyError)) {
      console.error('Error scrutinizing IC Memo section:', error);
    }
    const status = error instanceof MissingApiKeyError ? 503 : 500;
    return jsonResponse(
      { error: formatGeminiError(error, 'Failed to scrutinize section.') },
      status
    );
  }
}

async function handleScrutinizeAll(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    sections?: ScrutinySectionKey[];
    sourceId?: string;
    branchProposalSource?: IncomingBranchProposalSource | null;
    context?: Record<string, unknown>;
  }>(request);

  const targetSections: ScrutinySectionKey[] = (
    Array.isArray(body.sections) && body.sections.length > 0
      ? body.sections
      : Array.from(VALID_SCRUTINY_SECTIONS)
  ).filter((s): s is ScrutinySectionKey => VALID_SCRUTINY_SECTIONS.has(s));

  if (targetSections.length === 0) {
    return jsonResponse({ error: 'No valid sections specified for batch scrutiny.' }, 400);
  }

  const resolved = resolveBranchProposalSource(body.sourceId, body.branchProposalSource);
  if (!resolved.ok) {
    return jsonResponse({ error: resolved.error, code: resolved.code }, resolved.status);
  }

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }
  const ai = aiClient.ai;
  const context = body.context;

  return createSseResponse(request, async ({ writeEvent, isClosed }) => {
    const includesSamd = targetSections.includes('samdObservation');
    const independentQueue = targetSections.filter((s) => s !== 'samdObservation');
    const samdContext: Record<string, unknown> = { ...(context ?? {}) };

    const feedSamdContext = (section: ScrutinySectionKey, result: Record<string, unknown>) => {
      if (section === 'justification' && result.text) {
        samdContext.justificationLines = String(result.text);
      } else if (section === 'sec8SourceOfRepayment' && result.text) {
        samdContext.sourceOfRepayment = String(result.text);
      } else if (section === 'branchVisit' && result.text) {
        samdContext.branchVisitReport = String(result.text);
      } else if (section === 'sec13BranchRecommendation' && result.text) {
        samdContext.sec13BranchRecommendation = String(result.text);
      } else if (section === 'sec14IccdRecommendation' && result.text) {
        samdContext.sec14IccdRecommendation = String(result.text);
      } else if (
        section === 'sec4CibStatus' ||
        section === 'sec5LegalAction' ||
        section === 'sec7Security' ||
        section === 'sec10ClientParticulars'
      ) {
        samdContext[section] = result;
      }
    };

    const SAMD_PREREQ_SECTIONS = new Set<ScrutinySectionKey>([
      'justification',
      'sec4CibStatus',
      'sec5LegalAction',
      'sec7Security',
      'sec8SourceOfRepayment',
      'sec10ClientParticulars',
      'sec13BranchRecommendation',
      'sec14IccdRecommendation',
    ]);
    const pendingSamdPrereqs = new Set<ScrutinySectionKey>(
      independentQueue.filter((s) => SAMD_PREREQ_SECTIONS.has(s))
    );
    let samdPromise: Promise<void> | null = null;

    const runSamdObservation = async (): Promise<void> => {
      if (!includesSamd || isClosed()) return;
      const samdCompactCtx = buildCompactSectionContext('samdObservation', samdContext);
      const samdCacheKey = await getSectionCacheKey(
        resolved.source.sourceId,
        'samdObservation',
        samdCompactCtx
      );
      const cachedSamd = sectionResultCache.get(samdCacheKey);
      if (cachedSamd) {
        emitEvaluatedSection('samdObservation', cachedSamd);
        return;
      }
      try {
        const evaluated = await scrutinizeSingleSection(
          ai,
          'samdObservation',
          resolved.source,
          samdContext,
          isClosed
        );
        emitEvaluatedSection('samdObservation', evaluated);
      } catch (err) {
        if (!isClosed()) {
          writeEvent({
            type: 'error',
            section: 'samdObservation',
            error: formatGeminiError(err, 'Failed to scrutinize SAMD section.'),
          });
        }
      }
    };

    const maybeStartSamdEarly = () => {
      if (includesSamd && !samdPromise && pendingSamdPrereqs.size === 0 && !isClosed()) {
        samdPromise = runSamdObservation();
      }
    };

    const markSamdPrereqDone = (section: ScrutinySectionKey) => {
      if (pendingSamdPrereqs.delete(section)) {
        maybeStartSamdEarly();
      }
    };

    const emitEvaluatedSection = (
      section: ScrutinySectionKey,
      evaluated: {
        result: Record<string, unknown>;
        insufficient: boolean;
        insufficientReason: string;
      }
    ) => {
      feedSamdContext(section, evaluated.result);
      writeEvent({
        type: 'section',
        section,
        result: evaluated.result,
        insufficient: evaluated.insufficient,
        insufficientReason: evaluated.insufficientReason,
      });
      markSamdPrereqDone(section);
    };

    // Step 1: Serve already-cached unchanged sections immediately
    const uncachedQueue: ScrutinySectionKey[] = [];
    for (const sec of independentQueue) {
      const compactCtx = buildCompactSectionContext(sec, context);
      const cacheKey = await getSectionCacheKey(resolved.source.sourceId, sec, compactCtx);
      const cached = sectionResultCache.get(cacheKey);
      if (cached) {
        emitEvaluatedSection(sec, cached);
      } else {
        uncachedQueue.push(sec);
      }
    }

    maybeStartSamdEarly();

    // Step 2: Partition uncached sections into 6 balanced streaming groups split across both models
    const GROUP_SPECS: Array<{
      sections: ScrutinySectionKey[];
      preferredModel: SupportedScrutinyModel;
    }> = [
      {
        sections: ['justification', 'sec8SourceOfRepayment'],
        preferredModel: 'gemini-4-hydrogen',
      },
      {
        sections: ['sec4CibStatus', 'sec7Security'],
        preferredModel: 'gemini-4-hydrogen',
      },
      {
        sections: ['branchVisit', 'sec13BranchRecommendation'],
        preferredModel: 'gemini-4-hydrogen',
      },
      {
        sections: ['sec1NatureOfBusiness', 'sec2LiabilityOurBank', 'sec3LiabilityOtherUnits'],
        preferredModel: 'gemini-3.1-flash-lite',
      },
      {
        sections: ['sec5LegalAction', 'sec6AuditCompliance', 'sec9HoSanctions'],
        preferredModel: 'gemini-3.1-flash-lite',
      },
      {
        sections: ['sec10ClientParticulars', 'sec11Financials', 'sec14IccdRecommendation'],
        preferredModel: 'gemini-3.1-flash-lite',
      },
    ];

    const assigned = new Set<ScrutinySectionKey>(GROUP_SPECS.flatMap((g) => g.sections));
    const activeGroups = GROUP_SPECS.map((g) => ({
      sections: g.sections.filter((sec) => uncachedQueue.includes(sec)),
      preferredModel: g.preferredModel,
    })).filter((g) => g.sections.length > 0);
    const extraSections = uncachedQueue.filter((sec) => !assigned.has(sec));
    if (extraSections.length > 0) {
      activeGroups.push({ sections: extraSections, preferredModel: 'gemini-4-hydrogen' });
    }

    const batchContext = JSON.stringify({
      placeholders: compactPlainRecord(context?.placeholders),
      extractedSummaries: compactPlainRecord(context?.extractedSummaries),
    });

    const runStreamingGroup = async (
      groupSections: ScrutinySectionKey[],
      preferredModel: SupportedScrutinyModel
    ): Promise<void> => {
      if (groupSections.length === 0 || isClosed()) return;

      if (groupSections.length === 1) {
        const sec = groupSections[0];
        try {
          const evaluated = await scrutinizeSingleSection(
            ai,
            sec,
            resolved.source,
            context,
            isClosed
          );
          emitEvaluatedSection(sec, evaluated);
        } catch (err) {
          if (!isClosed()) {
            writeEvent({
              type: 'error',
              section: sec,
              error: formatGeminiError(err, 'Failed to scrutinize section.'),
            });
          }
          markSamdPrereqDone(sec);
        }
        return;
      }

      const emittedKeys = new Set<string>();
      let batchErrorMessage: string | null = null;
      let hitHardQuota = false;
      const needsMemoContext = groupSections.some((s) => SYNTHESIS_CONTEXT_SECTIONS.has(s));

      try {
        const { prompt, schema } = buildConsolidatedBatchSpec(groupSections);
        const contextSuffix = needsMemoContext
          ? `\n\nAdditional Verified IC Memo Context (from other uploaded documents & manual inputs):\n${batchContext}`
          : '';
        const parts: Array<
          { inlineData: { mimeType: string; data: string } } | { text: string }
        > = [
          ...resolved.source.imageParts,
          {
            text: `${prompt}

Uploaded Branch Proposal File: ${resolved.source.fileName}

Extracted Branch Proposal Text (may contain minor scanner OCR noise — cross-verify against attached page images when present):
${resolved.source.rawText}${contextSuffix}`,
          },
        ];

        const fullBuffer = await executeWithModelFallback(
          async (model) => {
            const stream = await ai.models.generateContentStream({
              model,
              contents: { parts },
              config: buildModelConfig(model, {
                systemInstruction: SCRUTINY_SYSTEM_INSTRUCTION,
                responseMimeType: 'application/json',
                responseSchema: schema,
              }),
            });

            let acc = '';
            for await (const chunk of stream) {
              if (isClosed()) break;
              const delta = chunk.text ?? '';
              if (!delta) continue;
              acc += delta;

              const completed = extractCompletedTopLevelObjects(acc, emittedKeys);
              for (const item of completed) {
                const sec = item.key as ScrutinySectionKey;
                if (!groupSections.includes(sec)) continue;
                const evaluated = evaluateSectionResult(sec, item.value);
                const cacheKey = await getSectionCacheKey(
                  resolved.source.sourceId,
                  sec,
                  buildCompactSectionContext(sec, context)
                );
                storeSectionCache(cacheKey, evaluated);
                emitEvaluatedSection(sec, evaluated);
              }
            }
            return acc;
          },
          isClosed,
          preferredModel
        );

        if (!isClosed() && fullBuffer.trim()) {
          const cleanedBuffer = stripJsonFences(fullBuffer);
          const salvaged = extractCompletedTopLevelObjects(cleanedBuffer, emittedKeys);
          for (const item of salvaged) {
            const sec = item.key as ScrutinySectionKey;
            if (!groupSections.includes(sec)) continue;
            const evaluated = evaluateSectionResult(sec, item.value);
            const cacheKey = await getSectionCacheKey(
              resolved.source.sourceId,
              sec,
              buildCompactSectionContext(sec, context)
            );
            storeSectionCache(cacheKey, evaluated);
            emitEvaluatedSection(sec, evaluated);
          }
          try {
            const finalParsed = JSON.parse(cleanedBuffer) as Record<
              string,
              Record<string, unknown>
            >;
            for (const sec of groupSections) {
              if (emittedKeys.has(sec)) continue;
              const rawObj = finalParsed[sec];
              if (rawObj && typeof rawObj === 'object') {
                emittedKeys.add(sec);
                const evaluated = evaluateSectionResult(sec, rawObj);
                const cacheKey = await getSectionCacheKey(
                  resolved.source.sourceId,
                  sec,
                  buildCompactSectionContext(sec, context)
                );
                storeSectionCache(cacheKey, evaluated);
                emitEvaluatedSection(sec, evaluated);
              }
            }
          } catch {
            // Handled below by missing-section recovery
          }
        }
      } catch (err) {
        const rawMsg = err instanceof Error ? err.message : String(err);
        hitHardQuota = isQuotaOrRateError(rawMsg) && isDailyQuotaError(rawMsg);
        batchErrorMessage = formatGeminiError(err, 'Failed to scrutinize section.');
      }

      const remaining = groupSections.filter((sec) => !emittedKeys.has(sec));
      if (remaining.length > 0 && !isClosed()) {
        if (hitHardQuota && batchErrorMessage) {
          for (const sec of remaining) {
            writeEvent({
              type: 'error',
              section: sec,
              error: batchErrorMessage,
            });
            markSamdPrereqDone(sec);
          }
        } else {
          await runWithConcurrency(remaining, 2, async (sec) => {
            if (isClosed()) return;
            try {
              const evaluated = await scrutinizeSingleSection(
                ai,
                sec,
                resolved.source,
                context,
                isClosed
              );
              emitEvaluatedSection(sec, evaluated);
            } catch (secErr) {
              if (!isClosed()) {
                writeEvent({
                  type: 'error',
                  section: sec,
                  error: formatGeminiError(
                    secErr,
                    batchErrorMessage || 'Failed to scrutinize section.'
                  ),
                });
              }
              markSamdPrereqDone(sec);
            }
          });
        }
      }
    };

    await Promise.all(
      activeGroups.map((group) => runStreamingGroup(group.sections, group.preferredModel))
    );
    if (includesSamd && !isClosed()) {
      await (samdPromise ?? runSamdObservation());
    }

    if (!isClosed()) {
      writeEvent({ type: 'done', sourceId: resolved.source.sourceId });
    }
  });
}

async function handleExtractStageSource(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    targetDocType: StageMemoDocType;
    sourceId?: string;
    memoSource?: IncomingBranchProposalSource | null;
    stageInputs?: Record<string, string>;
    existingContext?: Record<string, unknown>;
  }>(request);

  if (!body.targetDocType || !VALID_STAGE_DOCS.has(body.targetDocType)) {
    return jsonResponse({ error: 'Invalid target memo stage type.' }, 400);
  }

  const source = resolveOptionalStageSource(body.sourceId, body.memoSource);
  if (!source) {
    return jsonResponse(
      {
        error:
          'Uploaded document is empty or unreadable. Please upload a valid PDF, Word (.docx), Excel, or image memo file.',
      },
      400
    );
  }

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }

  try {
    const { prompt, schema } = buildExtractStagePromptAndSchema(
      body.targetDocType,
      source,
      body.stageInputs,
      body.existingContext
    );

    const parts: Array<{ inlineData: { mimeType: string; data: string } } | { text: string }> =
      source.imageParts.length > 0 ? [...source.imageParts, { text: prompt }] : [{ text: prompt }];

    const response = await executeWithModelFallback((model) =>
      aiClient.ai.models.generateContent({
        model,
        contents: { parts },
        config: buildModelConfig(model, {
          systemInstruction: SCRUTINY_SYSTEM_INSTRUCTION,
          responseMimeType: 'application/json',
          responseSchema: schema,
        }),
      })
    );

    const parsed = JSON.parse(stripJsonFences(response.text ?? '{}') || '{}') as Record<
      string,
      unknown
    >;
    return jsonResponse({
      sourceId: source.sourceId,
      fileName: source.fileName,
      extracted: parsed,
    });
  } catch (error) {
    if (!(error instanceof MissingApiKeyError)) {
      console.error('Error extracting stage source document:', error);
    }
    const status = error instanceof MissingApiKeyError ? 503 : 500;
    return jsonResponse(
      {
        error: formatGeminiError(error, 'Failed to read and scrutinize uploaded memo document.'),
      },
      status
    );
  }
}

async function handleScrutinizeStageSection(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    docType: StageMemoDocType;
    section: StageScrutinySectionKey;
    sourceId?: string;
    branchProposalSource?: IncomingBranchProposalSource | null;
    stageSource?: IncomingBranchProposalSource | null;
    context?: Record<string, unknown>;
  }>(request);

  if (
    !body.docType ||
    !VALID_STAGE_DOCS.has(body.docType) ||
    !STAGE_SECTIONS_MAP[body.docType].includes(body.section)
  ) {
    return jsonResponse({ error: 'Invalid memo stage or section key.' }, 400);
  }

  const source =
    resolveOptionalStageSource(body.sourceId, body.stageSource) ??
    resolveOptionalStageSource(body.sourceId, body.branchProposalSource);

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }

  try {
    const evaluated = await scrutinizeSingleStageSection(
      aiClient.ai,
      body.section,
      source,
      body.context
    );
    return jsonResponse({
      result: evaluated.result,
      insufficient: evaluated.insufficient,
      insufficientReason: evaluated.insufficientReason,
      sourceId: source?.sourceId,
    });
  } catch (error) {
    if (!(error instanceof MissingApiKeyError)) {
      console.error('Error scrutinizing stage memo section:', error);
    }
    const status = error instanceof MissingApiKeyError ? 503 : 500;
    return jsonResponse(
      { error: formatGeminiError(error, 'Failed to generate stage section.') },
      status
    );
  }
}

async function handleScrutinizeStageAll(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    docType: StageMemoDocType;
    sections?: StageScrutinySectionKey[];
    sourceId?: string;
    branchProposalSource?: IncomingBranchProposalSource | null;
    stageSource?: IncomingBranchProposalSource | null;
    context?: Record<string, unknown>;
  }>(request);

  if (!body.docType || !VALID_STAGE_DOCS.has(body.docType)) {
    return jsonResponse({ error: 'Invalid stage memo type.' }, 400);
  }

  const allowed = STAGE_SECTIONS_MAP[body.docType];
  const targetSections = (
    Array.isArray(body.sections) && body.sections.length > 0 ? body.sections : allowed
  ).filter((s): s is StageScrutinySectionKey => allowed.includes(s));

  if (targetSections.length === 0) {
    return jsonResponse({ error: 'No valid stage sections requested.' }, 400);
  }

  const source =
    resolveOptionalStageSource(body.sourceId, body.stageSource) ??
    resolveOptionalStageSource(body.sourceId, body.branchProposalSource);

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }
  const ai = aiClient.ai;
  const context = body.context;

  return createSseResponse(request, async ({ writeEvent, isClosed }) => {
    const contextStr = buildCompactStageContext(context);
    const contextHash = await hashString(contextStr);
    const uncached: StageScrutinySectionKey[] = [];

    for (const sec of targetSections) {
      const cacheKey = `${source?.sourceId ?? 'ctx_only'}::STAGE::${sec}::${contextHash}`;
      const cached = sectionResultCache.get(cacheKey);
      if (cached) {
        writeEvent({
          type: 'section',
          section: sec,
          result: cached.result,
          insufficient: cached.insufficient,
          insufficientReason: cached.insufficientReason,
        });
      } else {
        uncached.push(sec);
      }
    }

    if (uncached.length === 1 && !isClosed()) {
      const sec = uncached[0];
      try {
        const ev = await scrutinizeSingleStageSection(
          ai,
          sec,
          source,
          context,
          isClosed,
          contextStr
        );
        writeEvent({
          type: 'section',
          section: sec,
          result: ev.result,
          insufficient: ev.insufficient,
          insufficientReason: ev.insufficientReason,
        });
      } catch (err) {
        if (!isClosed()) {
          writeEvent({
            type: 'error',
            section: sec,
            error: formatGeminiError(err, 'Failed to generate stage section.'),
          });
        }
      }
    } else if (uncached.length > 1 && !isClosed()) {
      const emittedStageKeys = new Set<string>();
      let stageBatchError: string | null = null;
      let hitHardQuota = false;

      const evaluateAndEmitStage = (
        sec: StageScrutinySectionKey,
        rawObj: Record<string, unknown>
      ) => {
        const rawText = String(rawObj.text ?? '').trim();
        const cleanText = sanitizeAiMemoText(rawText);
        const modelReason = String(rawObj.insufficientReason ?? '').trim();
        const insufficient = Boolean(modelReason) || cleanText === '';
        const evaluated = {
          result: { text: cleanText, insufficientReason: modelReason },
          insufficient,
          insufficientReason:
            modelReason ||
            (!cleanText ? 'Required chained memo context or source data is unavailable.' : ''),
        };
        const cacheKey = `${source?.sourceId ?? 'ctx_only'}::STAGE::${sec}::${contextHash}`;
        storeSectionCache(cacheKey, evaluated);
        writeEvent({
          type: 'section',
          section: sec,
          result: evaluated.result,
          insufficient: evaluated.insufficient,
          insufficientReason: evaluated.insufficientReason,
        });
      };

      try {
        const { prompt, schema } = buildConsolidatedStageBatchSpec(uncached, context);
        const textPayload = `${prompt}

${source ? `Uploaded Branch Proposal File: ${source.fileName}\nExtracted Text:\n${source.rawText}\n` : ''}
Chained Memo & Verified Document Context (IC Memo -> MEC Memo -> Board Memo -> Sanction + Stage Inputs):
${contextStr}`;

        const icAi = (context?.icMemoAiSections ?? {}) as Record<string, unknown>;
        const hasPopulatedIc = Boolean(icAi.justification || icAi.samdObservation);
        const shouldAttachImages =
          Boolean(source) &&
          (uncached.includes('sanctionCrossVerifiedSummary') ||
            !hasPopulatedIc ||
            (source?.rawText?.trim().length ?? 0) < 500);

        const parts: Array<
          { inlineData: { mimeType: string; data: string } } | { text: string }
        > =
          shouldAttachImages && source
            ? [...source.imageParts, { text: textPayload }]
            : [{ text: textPayload }];

        const fullBuffer = await executeWithModelFallback(async (model) => {
          const stream = await ai.models.generateContentStream({
            model,
            contents: { parts },
            config: buildModelConfig(model, {
              systemInstruction: SCRUTINY_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema: schema,
            }),
          });

          let acc = '';
          for await (const chunk of stream) {
            if (isClosed()) break;
            const delta = chunk.text ?? '';
            if (!delta) continue;
            acc += delta;

            const completed = extractCompletedTopLevelObjects(acc, emittedStageKeys);
            for (const item of completed) {
              const sec = item.key as StageScrutinySectionKey;
              if (!uncached.includes(sec)) continue;
              evaluateAndEmitStage(sec, item.value);
            }
          }
          return acc;
        }, isClosed);

        if (!isClosed() && fullBuffer.trim()) {
          const cleanedBuffer = stripJsonFences(fullBuffer);
          const salvaged = extractCompletedTopLevelObjects(cleanedBuffer, emittedStageKeys);
          for (const item of salvaged) {
            const sec = item.key as StageScrutinySectionKey;
            if (!uncached.includes(sec)) continue;
            evaluateAndEmitStage(sec, item.value);
          }
          try {
            const finalParsed = JSON.parse(cleanedBuffer) as Record<
              string,
              Record<string, unknown>
            >;
            for (const sec of uncached) {
              if (emittedStageKeys.has(sec)) continue;
              const rawObj = finalParsed[sec];
              if (rawObj && typeof rawObj === 'object') {
                emittedStageKeys.add(sec);
                evaluateAndEmitStage(sec, rawObj);
              }
            }
          } catch {
            // Remaining unemitted sections handled below
          }
        }
      } catch (err) {
        const rawMsg = err instanceof Error ? err.message : String(err);
        hitHardQuota = isQuotaOrRateError(rawMsg) && isDailyQuotaError(rawMsg);
        stageBatchError = formatGeminiError(err, 'Failed to generate stage section.');
      }

      const remainingStage = uncached.filter((sec) => !emittedStageKeys.has(sec));
      if (remainingStage.length > 0 && !isClosed()) {
        if (hitHardQuota && stageBatchError) {
          for (const sec of remainingStage) {
            writeEvent({ type: 'error', section: sec, error: stageBatchError });
          }
        } else {
          await runWithConcurrency(remainingStage, 2, async (sec) => {
            if (isClosed()) return;
            try {
              const ev = await scrutinizeSingleStageSection(
                ai,
                sec,
                source,
                context,
                isClosed,
                contextStr
              );
              writeEvent({
                type: 'section',
                section: sec,
                result: ev.result,
                insufficient: ev.insufficient,
                insufficientReason: ev.insufficientReason,
              });
            } catch (secErr) {
              if (!isClosed()) {
                writeEvent({
                  type: 'error',
                  section: sec,
                  error: formatGeminiError(
                    secErr,
                    stageBatchError || 'Failed to generate stage section.'
                  ),
                });
              }
            }
          });
        }
      }
    }

    if (!isClosed()) {
      writeEvent({ type: 'done', sourceId: source?.sourceId });
    }
  });
}

async function handleGenerateSection(request: Request, env: WorkerEnv): Promise<Response> {
  const body = await readJsonBody<{
    section: 'justification' | 'branchVisit' | 'samdObservation';
    context: Record<string, unknown>;
  }>(request);

  if (!body.section || !body.context) {
    return jsonResponse({ error: 'Missing section type or memo context.' }, 400);
  }

  const aiClient = resolveAiClient(env);
  if (!aiClient.ok) {
    return jsonResponse({ error: aiClient.error }, aiClient.status);
  }

  const systemInstruction =
    'You are a Senior Credit Analyst at the Special Asset Management Division (SAMD), Head Office, Sammilito Islami Bank PLC (Union Bank PLC Unit), Dhaka. Write formal, concise, objective banking memorandum prose strictly grounded in the provided document data and figures in Million BDT up to 4 decimal places. Do not invent figures or facts not present in the context.';

  let userPrompt = '';
  if (body.section === 'justification') {
    userPrompt = `Scrutinize the IC Memo data (placeholders, settlement/waiver figures, Cost of Fund, security, classification, source of repayment) and all relevant details of the Branch Proposal below, and write points 1, 2, and 3 for placeholder #51# under "Justification of The Proposed Facility".
Format as EXACTLY 3 concise single-line numbered justification points separated by newlines ("1. ...", "2. ...", "3. ..."), covering: (1) client's current business/financial position and genuine distress without willful default, (2) recovery & settlement math (down payment / principal / cost of fund coverage & protection of bank interest in Million BDT up to 4 decimal places), and (3) immediate reduction of classified/NPL exposure and avoidance of prolonged litigation.
Do NOT include points 4 or 5 (those remain unchanged in the memo). Keep each point to one concise line. Do NOT use markdown bolding or asterisks.

Context:
${JSON.stringify(body.context, null, 2)}`;
  } else if (body.section === 'branchVisit') {
    userPrompt = `Scrutinize all relevant sections of the Branch Proposal (including Section 12 Branch Visit Report, Section 10 Client Particulars, office/factory addresses, last visit date, stock position, fixed assets, business net worth, Section 7 security details, Section 11 financials, and Section 13/15/16 branch recommendations) and the IC Memo client particulars below, and write a comprehensive Section 12 "Branch Visit Report" for the Head Office IC Memo.
CRITICAL REQUIREMENT: Write from the perspective of the branch while strictly treating the branch in the THIRD PERSON (e.g., "The officials of [Branch Name] Branch...", "Branch management conducted an inspection...", "The Branch observed that...", never use "we", "us", "our", or "our branch").
Include the visiting officials' names/designations if available, visit date, client/concern name, premises/factory/collateral inspected, physical stock/asset & operational business findings, client interaction, and branch verification outcome accurately. Write 1 to 2 comprehensive, formal banking paragraphs. Do NOT use markdown bolding or asterisks.

Context:
${JSON.stringify(body.context, null, 2)}`;
  } else if (body.section === 'samdObservation') {
    userPrompt = `Thoroughly scrutinize all uploaded documents and IC Memo figures/sections below, and write the Observation and Recommendation of SAMD.
Format in EXACTLY five (5) concise single-line numbered points separated by newlines ("1. ...", "2. ...", "3. ...", "4. ...", "5. ..."), covering strictly these five essential areas in order:
1. Justification of the proposed facility.
2. Client history.
3. Collateral security.
4. Legal cases.
5. SAMD Recommendation.
Express all financial figures in Million BDT up to 4 decimal places. Ensure every observation and recommendation is relevant to the proposal and strictly supported by the uploaded documents without inventing unsupported facts. Do NOT use markdown bolding or asterisks.

Context:
${JSON.stringify(body.context, null, 2)}`;
  } else {
    return jsonResponse({ error: 'Unknown section identifier.' }, 400);
  }

  try {
    const response = await executeWithModelFallback((model) =>
      aiClient.ai.models.generateContent({
        model,
        contents: userPrompt,
        config: buildModelConfig(model, { systemInstruction }),
      })
    );
    return jsonResponse({ text: (response.text ?? '').trim() });
  } catch (error) {
    if (!(error instanceof MissingApiKeyError)) {
      console.error('Error generating IC Memo section:', error);
    }
    const status = error instanceof MissingApiKeyError ? 503 : 500;
    return jsonResponse({ error: formatGeminiError(error, 'Failed to generate section.') }, status);
  }
}

async function handleSynchronizePreview(request: Request, env: WorkerEnv): Promise<Response> {
  const auth = resolveAiClient(env);
  if (!auth.ok) {
    return jsonResponse({ error: auth.error }, auth.status);
  }

  const body = await readJsonBody<{
    previewText?: string;
    currentMemo?: Record<string, unknown>;
    hasCustomTemplate?: boolean;
    isCustomEdited?: boolean;
    templateSlots?: Array<{
      slotId: string;
      part: string;
      kind: string;
      contextLabel: string;
      currentText: string;
    }>;
  }>(request);

  const previewText = typeof body.previewText === 'string' ? body.previewText.trim() : '';
  if (!previewText) {
    return jsonResponse({ error: 'Preview content is empty and cannot be synchronized.' }, 400);
  }

  const templateSlots = Array.isArray(body.templateSlots) ? body.templateSlots.slice(0, 700) : [];
  const hasCustomTemplate = Boolean(body.hasCustomTemplate && templateSlots.length > 0);
  const compactMemoStr = JSON.stringify(body.currentMemo ?? {});
  const compactSlotsStr = hasCustomTemplate ? JSON.stringify(templateSlots) : '[]';
  const syncCacheKey = await hashString(`${previewText}::${compactMemoStr}::${compactSlotsStr}`);

  const cachedSync = syncPreviewCache.get(syncCacheKey);
  if (cachedSync) {
    return jsonResponse(cachedSync);
  }

  try {
    const { syncPrompt, syncSchema, systemInstruction } = buildSynchronizePreviewPromptAndSchema(
      previewText,
      compactMemoStr,
      hasCustomTemplate,
      compactSlotsStr
    );

    const response = await executeWithModelFallback(
      (model) =>
        auth.ai.models.generateContent({
          model,
          contents: syncPrompt,
          config: {
            ...buildModelConfig(model, { systemInstruction }),
            responseMimeType: 'application/json',
            responseSchema: syncSchema,
          },
        }),
      undefined,
      'gemini-4-hydrogen'
    );

    const rawText = (response.text ?? '{}').trim();
    const parsed = JSON.parse(rawText) as Record<string, unknown>;
    const payload = {
      placeholderUpdates: Array.isArray(parsed.placeholderUpdates) ? parsed.placeholderUpdates : [],
      narrativeUpdates:
        parsed.narrativeUpdates && typeof parsed.narrativeUpdates === 'object'
          ? parsed.narrativeUpdates
          : {},
      sec7Updates:
        parsed.sec7Updates && typeof parsed.sec7Updates === 'object'
          ? parsed.sec7Updates
          : undefined,
      templateBindings: Array.isArray(parsed.templateBindings) ? parsed.templateBindings : [],
      extraPreviewSections: Array.isArray(parsed.extraPreviewSections)
        ? parsed.extraPreviewSections
        : [],
      syncSummary:
        typeof parsed.syncSummary === 'string'
          ? parsed.syncSummary
          : 'Preview contents synchronized with output fields.',
    };

    syncPreviewCache.set(syncCacheKey, payload);
    while (syncPreviewCache.size > MAX_CACHED_SYNC_RESULTS) {
      const oldest = syncPreviewCache.keys().next().value;
      if (oldest === undefined) break;
      syncPreviewCache.delete(oldest);
    }

    return jsonResponse(payload);
  } catch (error) {
    if (!(error instanceof MissingApiKeyError)) {
      console.error('Error synchronizing IC Memo preview:', error);
    }
    const status = error instanceof MissingApiKeyError ? 503 : 500;
    return jsonResponse(
      {
        error: formatGeminiError(error, 'Failed to synchronize IC Memo preview with export document.'),
      },
      status
    );
  }
}

const API_POST_ROUTES: Record<string, (request: Request, env: WorkerEnv) => Promise<Response>> = {
  '/api/gemini/cache-source': (req) => handleCacheSource(req),
  '/api/gemini/scrutinize-section': handleScrutinizeSection,
  '/api/gemini/scrutinize-all': handleScrutinizeAll,
  '/api/gemini/extract-stage-source': handleExtractStageSource,
  '/api/gemini/scrutinize-stage-section': handleScrutinizeStageSection,
  '/api/gemini/scrutinize-stage-all': handleScrutinizeStageAll,
  '/api/gemini/generate-section': handleGenerateSection,
  '/api/gemini/synchronize-preview': handleSynchronizePreview,
};

export default {
  async fetch(request: Request, env: WorkerEnv): Promise<Response> {
    const url = new URL(request.url);
    const { pathname } = url;

    if (pathname === '/api' || pathname.startsWith('/api/')) {
      const handler = API_POST_ROUTES[pathname];
      if (!handler) {
        return jsonResponse({ error: 'API endpoint not found.' }, 404);
      }

      if (request.method !== 'POST') {
        return jsonResponse({ error: 'Method not allowed. Use POST.' }, 405);
      }

      try {
        return await handler(request, env);
      } catch (error) {
        if (error instanceof PayloadError) {
          return jsonResponse({ error: error.message }, error.status);
        }
        if (error instanceof MissingApiKeyError) {
          return jsonResponse({ error: error.message }, 503);
        }
        console.error('Unexpected Cloudflare Worker API error:', error);
        return jsonResponse(
          {
            error:
              error instanceof Error ? error.message : 'Unexpected API server error.',
          },
          500
        );
      }
    }

    return env.ASSETS.fetch(request);
  },
};
