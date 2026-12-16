// Staged alongside Hachidori's service worker by build-hachidori.mjs.
import { extensionApi as chrome } from './browser-api.js';
import { failureReply, relay, SETUP_TARGET, TARGET, WORKER_TARGET } from './background-core.js';
import { handleWorkerRequest } from './background-requests.js';
import {
  answerUploadRequest,
  forwardToHost,
  getSharingClient,
  LOCAL_UPLOAD_OWNER,
  serialiseSharingTransition,
  sharingLinked,
} from './background-sharing.js';
import {
  allowLinkedImportRequest,
  LINKED_IMPORT_CAPABILITY,
  LINKED_IMPORT_TARGET,
} from './sharing-protocol.js';

function checkDestination(destination) {
  const client = getSharingClient().status();
  if (destination === null && !sharingLinked && !client.linked) return;
  if (
    sharingLinked &&
    client.connected &&
    client.address === destination?.address &&
    client.host?.name === destination?.name &&
    client.host?.capabilities.includes(LINKED_IMPORT_CAPABILITY)
  )
    return;
  throw new Error('Dictionary destination changed or disconnected. Refresh status.');
}

async function dispatch({ type, requestId, destination, ...fields }, sender) {
  checkDestination(destination);
  if (type === 'hd_setup_install') {
    const request = { target: SETUP_TARGET, type, requestId, sourceIds: fields.sourceIds };
    return sharingLinked ? forwardToHost(request, LINKED_IMPORT_CAPABILITY) : relay(request);
  }
  if (type === 'enable-dictionary') {
    const read = await handleWorkerRequest(
      { target: WORKER_TARGET, type: 'hd_state_read', requestId },
      sender,
    );
    if (!read.ok) return read;
    const { revision, dictionaries } = read.state;
    const request = {
      target: TARGET,
      type: 'hd_apply_state',
      requestId,
      baseRevision: revision,
      dictionaries: dictionaries.map((item) =>
        item.title === fields.title ? { ...item, enabled: true } : item,
      ),
    };
    checkDestination(destination);
    return sharingLinked ? forwardToHost(request, LINKED_IMPORT_CAPABILITY) : relay(request);
  }
  const upload = allowLinkedImportRequest({
    ...fields,
    target: LINKED_IMPORT_TARGET,
    type,
    requestId,
    replace: false,
  });
  return sharingLinked
    ? forwardToHost(upload, LINKED_IMPORT_CAPABILITY)
    : answerUploadRequest(upload, LOCAL_UPLOAD_OWNER);
}

chrome.runtime.onMessage.addListener((message, sender, respond) => {
  if (message?.target !== 'subminer-dictionary-setup') return false;
  if (
    sender.id !== chrome.runtime.id ||
    sender.url?.split(/[?#]/u)[0] !== chrome.runtime.getURL('settings.html')
  )
    return false;
  // Link, unlink and host switches use this same queue. Each upload frame must
  // still match the destination confirmed before the download began.
  serialiseSharingTransition(() => dispatch(message, sender)).then(respond, (error) =>
    respond(failureReply(message, error)),
  );
  return true;
});
