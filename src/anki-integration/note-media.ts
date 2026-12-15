import { DEFAULT_ANKI_CONNECT_CONFIG } from '../config';
import type { NoteUpdateWorkflowDeps, NoteUpdateWorkflowNoteInfo } from './note-update-workflow';

type NoteMediaDeps = Pick<
  NoteUpdateWorkflowDeps,
  | 'resolveConfiguredFieldName'
  | 'mergeFieldValue'
  | 'generateAudioFilename'
  | 'generateImageFilename'
  | 'getAnimatedImageLeadInSeconds'
  | 'logError'
  | 'logWarn'
> & { client: Pick<NoteUpdateWorkflowDeps['client'], 'storeMediaFile'> };

// Check the note at the time of generation, including after a YouTube cache wait.
export async function prepareNoteMedia(
  deps: NoteMediaDeps,
  note: NoteUpdateWorkflowNoteInfo,
  config: ReturnType<NoteUpdateWorkflowDeps['getConfig']>,
  request: {
    audioFieldName?: string;
    imageFieldName?: string;
    generateAudio?: () => Promise<Buffer | null>;
    generateImage?: (leadInSeconds: number) => Promise<Buffer | null>;
  },
) {
  const fields: Record<string, string> = {};
  const errors: string[] = [];
  let filename = '';

  const { generateAudio, generateImage } = request;
  const generators = {
    audio: generateAudio,
    image:
      generateImage && (async () => generateImage(await deps.getAnimatedImageLeadInSeconds(note))),
  };
  for (const kind of ['audio', 'image'] as const) {
    const generate = generators[kind];
    if (!generate) continue;

    const requested =
      (kind === 'audio' ? request.audioFieldName : request.imageFieldName) ??
      config.fields?.[kind] ??
      DEFAULT_ANKI_CONNECT_CONFIG.fields[kind];
    const field = deps.resolveConfiguredFieldName(note, requested);
    if (!field) {
      const issue = `missing ${kind} field "${requested}"`;
      errors.push(issue);
      deps.logWarn(issue, note.noteId);
      continue;
    }

    let stage = 'generation';
    try {
      const buffer = await generate();
      if (!buffer?.length) {
        errors.push(`${kind} generation failed`);
        deps.logWarn(`No ${kind} generated for note:`, note.noteId);
        continue;
      }
      const name = kind === 'audio' ? deps.generateAudioFilename() : deps.generateImageFilename();
      const value = kind === 'audio' ? `[sound:${name}]` : `<img src="${name}">`;
      const overwrite =
        kind === 'audio' ? config.behavior?.overwriteAudio : config.behavior?.overwriteImage;
      const merged = deps.mergeFieldValue(
        note.fields[field]?.value ?? '',
        value,
        overwrite !== false,
      );
      stage = 'upload';
      await deps.client.storeMediaFile(name, buffer);
      fields[field] = merged;
      filename = name;
    } catch (error) {
      errors.push(`${kind} ${stage} failed`);
      deps.logError(`${kind} ${stage} failed:`, error);
    }
  }
  return { fields, errors, filename };
}
