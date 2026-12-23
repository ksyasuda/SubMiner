import { DEFAULT_ANKI_CONNECT_CONFIG } from '../config';
import { getPreferredWordValueFromExtractedFields } from '../anki-field-config';
import type { MediaSourceSnapshot } from './media-source';
import type { SubtitleMiningContext } from '../types/subtitle';
import type {
  CardKind,
  MediaTimingReviewDecision,
  MediaTimingReviewRequest,
  WordCardKind,
} from '../types/anki';
import { prepareNoteMedia } from './note-media';
import type { ShowCardNotification } from './ui-feedback';
import { resolveWordCardKind } from './note-field-utils';
import { STATS_MINING_TAG } from '../shared/anki-source';

export interface NoteUpdateWorkflowNoteInfo {
  noteId: number;
  tags?: string[];
  fields: Record<string, { value: string }>;
}

export type NoteMediaSource = MediaSourceSnapshot & {
  range: { startTime: number; endTime: number };
  requiredCacheUrl?: Promise<string>;
};

export interface NoteUpdateWorkflowDeps {
  client: {
    notesInfo(noteIds: number[]): Promise<unknown>;
    updateNoteFields(noteId: number, fields: Record<string, string>): Promise<void>;
    storeMediaFile(filename: string, data: Buffer): Promise<void>;
    deleteNotes(noteIds: number[]): Promise<void>;
  };
  getConfig: () => {
    fields?: {
      word?: string;
      sentence?: string;
      audio?: string;
      image?: string;
      miscInfo?: string;
    };
    media?: {
      generateAudio?: boolean;
      generateImage?: boolean;
      imageType?: 'static' | 'avif';
      syncAnimatedImageToWordAudio?: boolean;
    };
    behavior?: {
      overwriteAudio?: boolean;
      overwriteImage?: boolean;
    };
  };
  getCurrentSubtitleText: () => string | undefined;
  getCurrentSubtitleStart: () => number | undefined;
  getEffectiveSentenceCardConfig: () => {
    sentenceField: string;
    lapisEnabled: boolean;
    kikuEnabled: boolean;
    fieldGroupingMode: 'auto' | 'manual' | 'disabled';
    wordCardKind?: WordCardKind;
  };
  isNoteInConfiguredDeck: (noteId: number) => Promise<boolean>;
  appendKnownWordsFromNoteInfo: (noteInfo: NoteUpdateWorkflowNoteInfo) => void;
  removeKnownWordNote: (noteId: number) => void;
  extractFields: (fields: Record<string, { value: string }>) => Record<string, string>;
  findDuplicateNote: (
    expression: string,
    excludeNoteId: number,
    noteInfo: NoteUpdateWorkflowNoteInfo,
  ) => Promise<number | null>;
  handleFieldGroupingAuto: (
    originalNoteId: number,
    newNoteId: number,
    newNoteInfo: NoteUpdateWorkflowNoteInfo,
    expression: string,
  ) => Promise<void>;
  handleFieldGroupingManual: (
    originalNoteId: number,
    newNoteId: number,
    newNoteInfo: NoteUpdateWorkflowNoteInfo,
    expression: string,
  ) => Promise<boolean>;
  processSentence: (mpvSentence: string, noteFields: Record<string, string>) => string;
  processSentenceFurigana?: (
    sentenceFurigana: string,
    noteFields: Record<string, string>,
  ) => string;
  generateSentenceFurigana?: (
    text: string,
    noteFields: Record<string, string>,
  ) => Promise<string | null>;
  setCardTypeFields: (
    updatedFields: Record<string, string>,
    availableFieldNames: string[],
    cardKind: CardKind,
  ) => void;
  resolveConfiguredFieldName: (
    noteInfo: NoteUpdateWorkflowNoteInfo,
    ...preferredNames: (string | undefined)[]
  ) => string | null;
  getAnimatedImageLeadInSeconds: (noteInfo: NoteUpdateWorkflowNoteInfo) => Promise<number>;
  mergeFieldValue: (existing: string, newValue: string, overwrite: boolean) => string;
  generateAudioFilename: () => string;
  captureMediaSource?: () => NoteMediaSource;
  generateAudio: (
    context?: SubtitleMiningContext,
    source?: NoteMediaSource,
  ) => Promise<Buffer | null>;
  generateImageFilename: () => string;
  generateImage: (
    animatedLeadInSeconds?: number,
    context?: SubtitleMiningContext,
    source?: NoteMediaSource,
  ) => Promise<Buffer | null>;
  formatMiscInfoPattern: (fallbackFilename: string, startTimeSeconds?: number) => string;
  consumeSubtitleMiningContext?: () => SubtitleMiningContext | null;
  captureSubtitleMediaContext?: () => SubtitleMiningContext | null;
  queuePendingYoutubeMediaUpdate?: (
    job: {
      noteId: number;
      noteInfo: NoteUpdateWorkflowNoteInfo;
      context?: SubtitleMiningContext;
      label: string | number;
    },
    source?: NoteMediaSource,
  ) => Promise<boolean>;
  addConfiguredTagsToNote: (noteId: number) => Promise<void>;
  showNotification: ShowCardNotification;
  showOsdNotification: (message: string) => void;
  beginUpdateProgress: (initialMessage: string) => void;
  endUpdateProgress: () => void;
  logWarn: (message: string, ...args: unknown[]) => void;
  logInfo: (message: string, ...args: unknown[]) => void;
  logError: (message: string, ...args: unknown[]) => void;
  reviewMediaTiming?: (
    request: Omit<MediaTimingReviewRequest, 'audioPadding' | 'maxMediaDuration'>,
  ) => Promise<MediaTimingReviewDecision>;
}

function normalizeSubtitleContextText(text: string): string {
  return text
    .replace(/<[^>]*>/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function hasUsableSubtitleContextTiming(context: SubtitleMiningContext): boolean {
  return (
    Number.isFinite(context.startTime) &&
    Number.isFinite(context.endTime) &&
    context.endTime > context.startTime
  );
}

function subtitleContextMatchesSentence(contextText: string, noteSentence: string): boolean {
  const normalizedContext = normalizeSubtitleContextText(contextText);
  const normalizedSentence = normalizeSubtitleContextText(noteSentence);
  if (!normalizedContext || !normalizedSentence) {
    return false;
  }
  return (
    normalizedContext === normalizedSentence ||
    normalizedContext.includes(normalizedSentence) ||
    normalizedSentence.includes(normalizedContext)
  );
}

export interface NoteUpdateOptions {
  skipFieldGrouping?: boolean;
  /**
   * For an existing note the dictionary just overwrote: add media and its MiscInfo, but leave
   * the sentence and card type alone, and never group or delete the note.
   */
  mediaOnly?: boolean;
}

export class NoteUpdateWorkflow {
  constructor(private readonly deps: NoteUpdateWorkflowDeps) {}

  private consumeMatchingSubtitleMiningContext(
    fields: Record<string, string>,
    sentenceField: string,
    configuredSentenceField?: string,
  ): SubtitleMiningContext | null {
    const context = this.deps.consumeSubtitleMiningContext?.() ?? null;
    if (!context || !hasUsableSubtitleContextTiming(context)) {
      return null;
    }

    const candidateFields = [
      sentenceField,
      configuredSentenceField,
      DEFAULT_ANKI_CONNECT_CONFIG.fields.sentence,
    ];
    const noteSentence = candidateFields
      .map((fieldName) => (fieldName ? fields[fieldName.toLowerCase()] : undefined))
      .find((value): value is string => typeof value === 'string' && value.trim().length > 0);

    if (!noteSentence || subtitleContextMatchesSentence(context.text, noteSentence)) {
      return context;
    }
    return null;
  }

  private async prepareSentenceFields(
    noteInfo: NoteUpdateWorkflowNoteInfo,
    fields: Record<string, string>,
    currentSubtitleText: string | undefined,
  ): Promise<{ fields: Record<string, string>; errors: string[] }> {
    const updatedFields: Record<string, string> = {};
    const errors: string[] = [];
    const configuredSentenceField =
      this.deps.getConfig().fields?.sentence ?? DEFAULT_ANKI_CONNECT_CONFIG.fields.sentence;
    const sentenceField = this.deps.resolveConfiguredFieldName(noteInfo, configuredSentenceField);
    if (sentenceField && currentSubtitleText) {
      updatedFields[sentenceField] = this.deps.processSentence(currentSubtitleText, fields);
      const wordCardKind = resolveWordCardKind(
        noteInfo,
        this.deps.getEffectiveSentenceCardConfig(),
      );
      if (wordCardKind) {
        this.deps.setCardTypeFields(updatedFields, Object.keys(noteInfo.fields), wordCardKind);
      }
    } else if (currentSubtitleText && configuredSentenceField) {
      errors.push(`missing sentence field "${configuredSentenceField}"`);
    }
    const sentenceFuriganaField = this.deps.resolveConfiguredFieldName(
      noteInfo,
      'SentenceFurigana',
    );
    const existingSentenceFurigana = sentenceFuriganaField
      ? noteInfo.fields[sentenceFuriganaField]?.value || ''
      : '';
    const sentenceChanged =
      sentenceField &&
      currentSubtitleText &&
      normalizeSubtitleContextText(currentSubtitleText) !==
        normalizeSubtitleContextText(noteInfo.fields[sentenceField]?.value ?? '');
    if (sentenceFuriganaField && sentenceChanged) {
      let furigana: string | null = null;
      try {
        furigana =
          (await this.deps.generateSentenceFurigana?.(currentSubtitleText, fields)) ?? null;
      } catch (error) {
        this.deps.logWarn('Failed to regenerate sentence furigana:', error);
      }
      // Empty furigana lets card templates fall back to the updated Sentence field.
      updatedFields[sentenceFuriganaField] = furigana ?? '';
    } else if (
      sentenceFuriganaField &&
      existingSentenceFurigana &&
      this.deps.processSentenceFurigana
    ) {
      const processedSentenceFurigana = this.deps.processSentenceFurigana(
        existingSentenceFurigana,
        fields,
      );
      if (processedSentenceFurigana !== existingSentenceFurigana) {
        updatedFields[sentenceFuriganaField] = processedSentenceFurigana;
      }
    }
    return { fields: updatedFields, errors };
  }

  async execute(noteId: number, options?: NoteUpdateOptions): Promise<void> {
    const mediaOnly = options?.mediaOnly === true;
    const source = this.deps.captureMediaSource?.();
    const liveContext = this.deps.captureSubtitleMediaContext?.() ?? null;
    const liveText = this.deps.getCurrentSubtitleText();
    const liveStart = this.deps.getCurrentSubtitleStart();
    this.deps.beginUpdateProgress('Updating card');
    let noteLabel: string | number = noteId;
    let updateFinished = false;
    const errors: string[] = [];
    try {
      const notesInfoResult = await this.deps.client.notesInfo([noteId]);
      const noteInfo = (notesInfoResult as NoteUpdateWorkflowNoteInfo[] | null)?.[0];
      if (!noteInfo?.fields) {
        this.deps.logWarn('Card not found:', noteId);
        this.deps.showOsdNotification(`Card update failed: note ${noteId} not found`);
        return;
      }

      if (noteInfo.tags?.includes(STATS_MINING_TAG)) {
        this.deps.appendKnownWordsFromNoteInfo(noteInfo);
        return;
      }
      if (!(await this.deps.isNoteInConfiguredDeck(noteId))) {
        this.deps.logInfo('Skipping card outside the configured deck:', noteId);
        this.deps.showOsdNotification('Card not updated: it is outside the configured Anki deck');
        return;
      }
      const fields = this.deps.extractFields(noteInfo.fields);
      const config = this.deps.getConfig();

      const expressionText = getPreferredWordValueFromExtractedFields(fields, config).trim();
      const hasExpressionText = expressionText.length > 0;
      if (!hasExpressionText) {
        // Some note types omit Expression/Word; still run enrichment updates and skip duplicate checks.
        this.deps.logWarn(
          'No expression/word field found in card; skipping duplicate checks but continuing update:',
          noteId,
        );
      }

      const sentenceCardConfig = this.deps.getEffectiveSentenceCardConfig();
      const shouldRunFieldGrouping =
        !mediaOnly &&
        !options?.skipFieldGrouping &&
        sentenceCardConfig.fieldGroupingMode !== 'disabled';
      let duplicateNoteId: number | null = null;
      if (shouldRunFieldGrouping && hasExpressionText) {
        duplicateNoteId = await this.deps.findDuplicateNote(expressionText, noteId, noteInfo);
      }

      const updatedFields: Record<string, string> = {};
      const configuredSentenceField =
        config.fields?.sentence ?? DEFAULT_ANKI_CONNECT_CONFIG.fields.sentence;
      const sentenceField = this.deps.resolveConfiguredFieldName(noteInfo, configuredSentenceField);
      const subtitleMiningContext = this.consumeMatchingSubtitleMiningContext(
        fields,
        sentenceField ?? configuredSentenceField,
        configuredSentenceField,
      );
      let mediaTimingContext = subtitleMiningContext ?? liveContext;
      let skipMedia = false;
      let reviewedSentenceText: string | undefined;
      noteLabel = hasExpressionText ? expressionText : noteId;

      if (mediaTimingContext) {
        const timingDecision = this.deps.reviewMediaTiming
          ? await this.deps.reviewMediaTiming({
              kind: 'word',
              text: mediaTimingContext.text,
              startTime: mediaTimingContext.startTime,
              endTime: mediaTimingContext.endTime,
              noteId,
              ...(mediaOnly ? { existingCard: true } : {}),
            })
          : ({ action: 'use-original' } as const);
        if (timingDecision.action === 'discard' && !mediaOnly) {
          try {
            await this.deps.client.deleteNotes([noteId]);
          } catch (error) {
            const message = error instanceof Error ? error.message : String(error);
            this.deps.logError('Failed to delete discarded card:', message);
            this.deps.showOsdNotification(`Card deletion failed: ${message}`);
            return;
          }
          this.deps.removeKnownWordNote(noteId);
          this.deps.showOsdNotification('Card deleted.');
          return;
        }
        if (timingDecision.action === 'confirm') {
          reviewedSentenceText = timingDecision.text?.trim() || undefined;
          mediaTimingContext = {
            ...mediaTimingContext,
            ...(reviewedSentenceText !== undefined ? { text: reviewedSentenceText } : {}),
            startTime: timingDecision.startTime,
            endTime: timingDecision.endTime,
            mediaPaddingSeconds: 0,
            ...(timingDecision.screenshotTime !== undefined
              ? { screenshotTime: timingDecision.screenshotTime }
              : {}),
          };
        } else if (timingDecision.action === 'skip-media' || timingDecision.action === 'discard') {
          skipMedia = true;
        }
      }

      this.deps.appendKnownWordsFromNoteInfo(noteInfo);

      if (!mediaOnly) {
        const sentenceUpdate = await this.prepareSentenceFields(
          noteInfo,
          fields,
          reviewedSentenceText ?? subtitleMiningContext?.text ?? liveText,
        );
        Object.assign(updatedFields, sentenceUpdate.fields);
        errors.push(...sentenceUpdate.errors);
      }

      const generateAudio = !skipMedia && config.media?.generateAudio !== false;
      const generateImage = !skipMedia && config.media?.generateImage !== false;
      const mediaCacheQueued =
        (generateAudio || generateImage) && this.deps.queuePendingYoutubeMediaUpdate
          ? await this.deps.queuePendingYoutubeMediaUpdate(
              {
                noteId,
                noteInfo,
                context: mediaTimingContext ?? undefined,
                label: noteLabel,
              },
              source,
            )
          : false;

      if (!mediaCacheQueued) {
        const media = await prepareNoteMedia(this.deps, noteInfo, config, {
          generateAudio: generateAudio
            ? () => this.deps.generateAudio(mediaTimingContext ?? undefined, source)
            : undefined,
          generateImage: generateImage
            ? (leadIn) => this.deps.generateImage(leadIn, mediaTimingContext ?? undefined, source)
            : undefined,
        });
        Object.assign(updatedFields, media.fields);
        errors.push(...media.errors);

        if (config.fields?.miscInfo && (!mediaOnly || media.filename)) {
          const miscInfo = this.deps.formatMiscInfoPattern(
            media.filename,
            mediaTimingContext?.startTime ?? liveStart,
          );
          const miscInfoField = this.deps.resolveConfiguredFieldName(
            noteInfo,
            config.fields.miscInfo,
          );
          if (miscInfo && miscInfoField) {
            updatedFields[miscInfoField] = miscInfo;
          }
        }
      }

      const updatePerformed = Object.keys(updatedFields).length > 0;
      if (updatePerformed) {
        await this.deps.client.updateNoteFields(noteId, updatedFields);
        await this.deps.addConfiguredTagsToNote(noteId);
        this.deps.logInfo('Updated card fields for:', noteLabel);
      }

      updateFinished = true;
      if (errors.length) {
        await this.deps.showNotification(noteId, noteLabel, {
          status: updatePerformed ? 'partial' : 'failed',
          detail: errors.join(', '),
        });
      } else if (mediaCacheQueued) {
        await this.deps.showNotification(noteId, noteLabel, { status: 'queued' });
      } else if (updatePerformed) {
        await this.deps.showNotification(noteId, noteLabel);
      }

      if (shouldRunFieldGrouping && hasExpressionText && duplicateNoteId !== null) {
        let noteInfoForGrouping = noteInfo;
        if (updatePerformed) {
          const refreshedInfoResult = await this.deps.client.notesInfo([noteId]);
          const refreshedInfo = refreshedInfoResult as NoteUpdateWorkflowNoteInfo[];
          if (!refreshedInfo || refreshedInfo.length === 0) {
            this.deps.logWarn('Card not found after update:', noteId);
            return;
          }
          noteInfoForGrouping = refreshedInfo[0]!;
        }

        if (sentenceCardConfig.fieldGroupingMode === 'auto') {
          await this.deps.handleFieldGroupingAuto(
            duplicateNoteId,
            noteId,
            noteInfoForGrouping,
            expressionText,
          );
          return;
        }
        if (sentenceCardConfig.fieldGroupingMode === 'manual') {
          await this.deps.handleFieldGroupingManual(
            duplicateNoteId,
            noteId,
            noteInfoForGrouping,
            expressionText,
          );
        }
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      this.deps.logError('Error processing new card:', message);
      if (!updateFinished) {
        errors.unshift(
          message.includes('note was not found')
            ? 'note not found'
            : 'could not update fields in Anki',
        );
        await this.deps.showNotification(noteId, noteLabel, {
          status: 'failed',
          detail: errors.join(', '),
        });
      }
    } finally {
      this.deps.endUpdateProgress();
    }
  }
}
