/* global createMcpAppBridge */

(() => {
  'use strict';

  // Long enough for an approval prompt in the host; each progress notification starts it over
  const CALL_TIMEOUT_MS = 10 * 60 * 1000;
  // Bidi controls and marks can make text read in another order than it is sent: one
  // address like another, or the digit groups of an account number swapped
  const BIDI = /[\u061C\u200E\u200F\u202A-\u202E\u2066-\u2069]/g;

  let config = {};
  try {
    config = JSON.parse(document.getElementById('mcp-app-config').textContent) || {};
  } catch {
    // Unfilled placeholder: the view can still show the creation result
  }
  // Role -> tool name, and only for tools this server has registered
  const tools = isObject(config.tools) ? config.tools : {};

  const els = {
    subject: document.getElementById('subject'),
    fields: document.getElementById('fields'),
    body: document.getElementById('body'),
    review: document.getElementById('review'),
    manual: document.getElementById('manual'),
    open: document.getElementById('open'),
    status: document.getElementById('status'),
  };

  const state = {
    // Arguments of the tool call that created the draft
    input: undefined,
    draft: undefined,
    readStarted: false,
    reading: false,
    error: undefined,
  };

  const bridge = createMcpAppBridge({
    name: 'ms-365-mail-draft',
    onToolInput(args) {
      state.input = args;
    },
    onToolResult(result) {
      try {
        const draft = bridge.readToolResult(result, 'Creating the draft failed.');
        if (!isObject(draft) || !str(draft.id)) {
          throw new Error('The result does not include the draft, so it is not shown here.');
        }
        if (draft.isDraft === false) throw new Error('This message is no longer a draft.');
        state.draft = draft;
      } catch (error) {
        state.error = error.message;
      }
      render();
      readOnOpen();
    },
    onToolCancelled() {
      state.error = 'Creating the draft was cancelled.';
      render();
    },
    onReady() {
      render();
      readOnOpen();
    },
    onInitError(error) {
      state.error = 'Could not connect to the host: ' + error.message;
      render();
    },
  });

  els.open.addEventListener('click', openInOutlook);

  // The view shows the draft as it reads it itself, not the result that opened it: a select in
  // the model's call can leave fields out. If the host can't read, show the creation result.
  async function readOnOpen() {
    if (!state.draft || state.readStarted || !canRead()) return;
    state.readStarted = true;
    state.reading = true;
    render();
    try {
      const current = await readDraft();
      if (current.isDraft === false) {
        state.draft = undefined;
        throw new Error('This message is no longer a draft.');
      }
      state.draft = current;
    } catch (error) {
      state.error = (error && error.message) || String(error);
    }
    state.reading = false;
    render();
  }

  async function readDraft() {
    const result = await bridge.callTool(tools.get, mailboxArgs(), {
      timeout: CALL_TIMEOUT_MS,
    });
    const draft = bridge.readToolResult(result, 'Reading the draft failed.');
    if (!isObject(draft) || draft.id !== state.draft.id) {
      throw new Error('This result is not the draft.');
    }
    return draft;
  }

  // The draft's own id, in the mailbox it was created in: for a reply or forward draft, the
  // input's messageId is the mail it answers
  function mailboxArgs() {
    const input = state.input || {};
    const args = { messageId: state.draft.id };
    const userId = str(input.userId) || str(input['user-id']);
    if (userId) args.userId = userId;
    const account = str(input.account);
    if (account) args.account = account;
    return args;
  }

  function canOpenDraft() {
    return Boolean(
      state.draft &&
      !state.reading &&
      !state.error &&
      bridge.canOpenOutlookDraft(state.draft.webLink)
    );
  }

  async function openInOutlook() {
    if (!canOpenDraft()) return;
    try {
      const result = await bridge.openOutlookDraft(state.draft.webLink);
      if (result && result.isError) throw new Error('The host did not open the link.');
    } catch {
      state.error = 'Could not open the draft in Outlook.';
      render();
    }
  }

  function render() {
    const draft = state.draft;
    els.subject.hidden = !draft;
    els.subject.textContent = draft ? clean(draft.subject) || '(no subject)' : '';
    els.fields.replaceChildren(...(draft ? fields(draft) : []));
    const body = draft ? bodyText(draft) : '';
    els.body.textContent = body;
    els.body.hidden = !body;
    els.review.hidden = !draft;
    const openable = canOpenDraft();
    els.open.hidden = !openable;
    els.manual.hidden = !draft || state.reading || openable;
    if (state.error) setStatus(state.error, true);
    else if (!draft) setStatus('Loading...', false);
    else if (state.reading) setStatus('Reading the draft...', false);
    else setStatus('', false);
  }

  function fields(draft) {
    const rows = [];
    const from = recipientText(draft.from);
    if (from) rows.push(...field('From', from));
    rows.push(...field('To', recipientsText(draft.toRecipients) || 'Nobody yet'));
    const cc = recipientsText(draft.ccRecipients);
    if (cc) rows.push(...field('Cc', cc));
    const bcc = recipientsText(draft.bccRecipients);
    if (bcc) rows.push(...field('Bcc', bcc));
    // A draft can send the answers to someone else
    const replyTo = recipientsText(draft.replyTo);
    if (replyTo) rows.push(...field('Reply to', replyTo));
    return rows;
  }

  function field(label, value) {
    return [span('label', label), span('value', value)];
  }

  // Every address is written out: a display name alone can claim to be anyone
  function recipientText(recipient) {
    const email =
      isObject(recipient) && isObject(recipient.emailAddress) ? recipient.emailAddress : {};
    const address = clean(email.address);
    const name = clean(email.name);
    if (!address) return name ? name + ' (no address)' : '';
    return name && name.toLowerCase() !== address.toLowerCase()
      ? name + ' <' + address + '>'
      : address;
  }

  function recipientsText(list) {
    return Array.isArray(list) ? list.map(recipientText).filter(Boolean).join(', ') : '';
  }

  // Bidi controls can make one address read like another, so they never reach the view
  function clean(value) {
    const text = str(value) && value.replace(BIDI, '').trim();
    return text || undefined;
  }

  // This server asks Graph for text bodies, so the view's own read has the whole body as text,
  // which in practice writes out link and image addresses. The view never turns HTML into text
  // itself: before its read, or when the server gives HTML (MS365_MCP_BODY_FORMAT=html), it
  // shows only Graph's preview of the first 255 characters.
  function wholeBody(draft) {
    const body = isObject(draft.body) ? draft.body : {};
    return String(body.contentType).toLowerCase() === 'text' && typeof body.content === 'string';
  }

  // Without bidi controls and marks, the body reads in the order it is sent
  function bodyText(draft) {
    const text = wholeBody(draft) ? draft.body.content : str(draft.bodyPreview) || '';
    return text.replace(BIDI, '').trim();
  }

  function canRead() {
    return Boolean(bridge.capabilities.serverTools && str(tools.get));
  }

  function span(className, text) {
    const el = document.createElement('span');
    el.className = className;
    el.textContent = text;
    return el;
  }

  function setStatus(text, isError) {
    els.status.textContent = text;
    els.status.hidden = !text;
    els.status.classList.toggle('error', Boolean(isError));
  }

  function isObject(value) {
    return typeof value === 'object' && value !== null && !Array.isArray(value);
  }

  function str(value) {
    return typeof value === 'string' && value ? value : undefined;
  }
})();
