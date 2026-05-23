// ==UserScript==
// @name         ChatGPT Conversation Word Backup
// @namespace    local.chatgpt.word.backup
// @version      1.1.25
// @description  Save a ChatGPT conversation as a Word-compatible .doc backup, with separate image toggles for user and GPT messages.
// @author       Codex
// @match        *://chatgpt.com/*
// @match        *://*.chatgpt.com/*
// @match        *://chat.openai.com/*
// @match        *://*.chat.openai.com/*
// @include      /^https?:\/\/([^/]+\.)?chatgpt\.com\/.*$/
// @include      /^https?:\/\/([^/]+\.)?chat\.openai\.com\/.*$/
// @grant        GM_xmlhttpRequest
// @grant        unsafeWindow
// @connect      *
// @run-at       document-start
// ==/UserScript==

(function () {
  "use strict";

  const STYLE_ID = "cgpt-word-backup-style";
  const PANEL_ID = "cgpt-word-backup-panel";
  const BUTTON_ID = "cgpt-word-backup-button";
  const IMAGE_VIEWER_ID = "cgpt-word-image-viewer";
  const SCRIPT_BUILD = "1.1.25-image-viewer-close-fix-20260523";
  const UI_POSITION_KEY = "cgpt-word-backup-ui-position-v2";
  const AUTO_CONFIG_KEY = "cgpt-word-backup-auto-config-v1";
  const AUTO_STATS_KEY_PREFIX = "cgpt-word-backup-auto-stats-v1:";
  const AUTO_DB_NAME = "cgpt-word-backup-auto";
  const AUTO_DB_STORE = "handles";
  const AUTO_DIR_KEY = "auto-save-directory";
  const AUTO_DEFAULT_INTERVAL_MINUTES = 10;
  const AUTO_RUN_TIMEOUT_MS = 90000;
  const AUTO_LOCK_STALE_MS = 120000;
  const AUTO_FETCH_TIMEOUT_MS = 15000;
  const AUTO_IMAGE_LOAD_TIMEOUT_MS = 12000;
  const DOCX_TABLE_MAX_COLUMNS = 24;
  const IMAGE_HEADER_BASE64_CHARS = 131072;
  let autoSaveTimer = null;
  let autoSaveBusy = false;
  let autoSaveBusySince = 0;
  let autoSaveRunToken = 0;
  let autoSaveAbortController = null;
  let imageViewerState = null;
  const CHATGPT_CONVERSATION_API_RE = /\/backend-api\/conversation\/([^/?#]+)/;
  let chatGptConversationPayload = null;
  let chatGptConversationPayloadAt = 0;
  let chatGptConversationPayloadConversationId = "";
  let chatGptConversationWarmPromise = null;
  let chatGptConversationWarmConversationId = "";

  function conversationIdFromLocation() {
    const match = location.pathname.match(/\/c\/([^/?#]+)/);
    return match ? match[1] : "";
  }

  function cacheChatGptConversationPayload(payload, conversationId = "") {
    if (!payload || !payload.mapping) return;
    const currentId = conversationId || payload.conversation_id || payload.id || conversationIdFromLocation();
    chatGptConversationPayload = payload;
    chatGptConversationPayloadAt = Date.now();
    chatGptConversationPayloadConversationId = currentId;
    try {
      unsafeWindow.__cgptWordBackupConversationPayload = {
        payload,
        conversationId: currentId,
        cachedAt: chatGptConversationPayloadAt,
      };
    } catch (_error) {}
  }

  function getCachedChatGptConversationPayload() {
    const currentId = conversationIdFromLocation();
    try {
      const exposed = unsafeWindow.__cgptWordBackupConversationPayload;
      if (
        exposed &&
        exposed.payload &&
        exposed.payload.mapping &&
        (!currentId || !exposed.conversationId || exposed.conversationId === currentId)
      ) {
        return exposed.payload;
      }
    } catch (_error) {}
    if (currentId && chatGptConversationPayloadConversationId && chatGptConversationPayloadConversationId !== currentId) return null;
    return chatGptConversationPayload;
  }

  function installChatGptConversationFetchCapture() {
    const targetWindow = typeof unsafeWindow !== "undefined" ? unsafeWindow : window;
    if (!targetWindow || targetWindow.__cgptWordBackupFetchCaptureInstalled) return;
    const nativeFetch = targetWindow.fetch;
    if (typeof nativeFetch !== "function") return;
    targetWindow.__cgptWordBackupFetchCaptureInstalled = true;
    targetWindow.fetch = function patchedChatGptFetch(input, init) {
      const responsePromise = nativeFetch.apply(this, arguments);
      try {
        const url = typeof input === "string" ? input : (input && input.url) || "";
        const match = new URL(url, location.href).href.match(CHATGPT_CONVERSATION_API_RE);
        if (match) {
          responsePromise.then((response) => {
            if (!response || !response.ok) return;
            response.clone().json().then((payload) => cacheChatGptConversationPayload(payload, match[1])).catch(() => {});
          }).catch(() => {});
        }
      } catch (_error) {}
      return responsePromise;
    };
  }

  function chatGptPageFetch(input, init) {
    const targetWindow = typeof unsafeWindow !== "undefined" ? unsafeWindow : window;
    const fetchFn = targetWindow && typeof targetWindow.fetch === "function" ? targetWindow.fetch : fetch;
    return fetchFn.call(targetWindow || window, input, init);
  }

  function warmChatGptConversationPayload(force = false) {
    const conversationId = conversationIdFromLocation();
    if (!conversationId) return Promise.resolve(null);
    const cached = getCachedChatGptConversationPayload();
    if (!force && cached) return Promise.resolve(cached);
    if (!force && chatGptConversationWarmPromise && chatGptConversationWarmConversationId === conversationId) {
      return chatGptConversationWarmPromise;
    }

    chatGptConversationWarmConversationId = conversationId;
    chatGptConversationWarmPromise = chatGptPageFetch(`/backend-api/conversation/${conversationId}`, {
      credentials: "include",
      cache: "no-store",
      headers: { Accept: "application/json", "OAI-Language": navigator.language || "zh-CN" },
    })
      .then((response) => response && response.ok ? response.json() : null)
      .then((payload) => {
        if (payload) cacheChatGptConversationPayload(payload, conversationId);
        return payload;
      })
      .catch(() => null);
    return chatGptConversationWarmPromise;
  }

  function orderedMessagesFromPayload(payload) {
    const mapping = payload && payload.mapping;
    if (!mapping || typeof mapping !== "object") return [];
    const ordered = [];
    const seen = new Set();
    let node = mapping[payload.current_node];
    while (node && !seen.has(node.id)) {
      seen.add(node.id);
      if (node.message) ordered.push(node.message);
      node = mapping[node.parent];
    }
    if (ordered.length) return ordered.reverse();
    return Object.values(mapping)
      .filter((item) => item && item.message)
      .sort((a, b) => Number(a.message.create_time || a.message.update_time || 0) - Number(b.message.create_time || b.message.update_time || 0))
      .map((item) => item.message);
  }

  function structuredValueHasThinkingSignal(value) {
    return typeof value === "string" && /(?:^|[^a-z0-9])(?:thoughts?|reasoning|chain[_ -]?of[_ -]?thought|cot|analysis)(?:$|[^a-z0-9])/i.test(value);
  }

  function apiMessageRecipient(message) {
    return String(
      message && (
        message.recipient ||
        message.metadata?.recipient ||
        message.metadata?.recipient_name ||
        ""
      ) || ""
    ).trim();
  }

  function apiMessageContentType(message) {
    return String(
      message && (
        message.content?.content_type ||
        message.metadata?.content_type ||
        ""
      ) || ""
    ).trim();
  }

  function apiMessageHasInternalRecipient(message) {
    const recipient = apiMessageRecipient(message);
    return !!recipient && !/^(?:all|everyone|user|assistant)$/i.test(recipient);
  }

  function apiMessageLooksInternalTool(message) {
    const contentType = apiMessageContentType(message);
    return /^(?:code|execution_output|tool[_-]?(?:call|result|response)?|computer_call_output)$/i.test(contentType);
  }

  function objectHasThinkingSignal(value, depth = 0) {
    if (!value || typeof value !== "object" || depth > 5) return false;
    const thinkingKey = /(?:thoughts?|chain[_-]?of[_-]?thought|cot|reasoning[_-]?(?:content|text|summary|steps?)|analysis[_-]?(?:content|text|summary|steps?))/i;
    const typedKey = /^(?:channel|message_type|content_type|type|status)$/i;
    const hiddenKey = /^(?:(?:is_)?(?:visually_)?hidden(?:_from_conversation)?|hidden_from_conversation|is_hidden)$/i;

    for (const [key, child] of Object.entries(value)) {
      const keyText = String(key || "");
      if (hiddenKey.test(keyText) && child === true) return true;
      if (thinkingKey.test(keyText) && child !== false && child !== null && child !== undefined && child !== "") return true;
      if (typedKey.test(keyText) && structuredValueHasThinkingSignal(child)) return true;
      if (child && typeof child === "object" && objectHasThinkingSignal(child, depth + 1)) return true;
    }

    return false;
  }

  function apiMessageHidden(message) {
    const metadata = message && message.metadata || {};
    return !!(
      metadata.is_visually_hidden_from_conversation ||
      metadata.is_visually_hidden ||
      metadata.hidden ||
      apiMessageHasInternalRecipient(message) ||
      apiMessageLooksInternalTool(message) ||
      objectHasThinkingSignal(message)
    );
  }

  function apiPartText(part) {
    if (typeof part === "string") return part;
    if (!part || typeof part !== "object") return "";
    if (objectHasThinkingSignal(part)) return "";
    if (typeof part.text === "string") return part.text;
    if (typeof part.content === "string") return part.content;
    if (typeof part.transcript === "string") return part.transcript;
    if (typeof part.caption === "string") return part.caption;
    if (part.content && typeof part.content.text === "string") return part.content.text;
    return "";
  }

  function decodeApiJsonString(value) {
    try {
      return JSON.parse(`"${String(value || "").replace(/"/g, '\\"')}"`);
    } catch (_error) {
      return String(value || "")
        .replace(/\\"/g, '"')
        .replace(/\\\\/g, "\\")
        .replace(/\\n/g, "\n")
        .replace(/\\t/g, "\t");
    }
  }

  function normalizeApiMathWidgetText(value) {
    return String(value || "").replace(
      /(?:genu\S*\s*)?\{("math_(block|inline)_widget[^"]*"\s*:\s*\{\s*"content"\s*:\s*"((?:\\.|[^"\\])*)"\s*\})\s*\}/g,
      (_match, _body, kind, content) => {
        const formula = decodeApiJsonString(content).trim();
        if (!formula) return "";
        return kind === "inline" ? `\\(${formula}\\)` : `\n\\[\n${formula}\n\\]\n`;
      }
    );
  }

  function apiMessageText(message) {
    const content = message && message.content || {};
    const parts = Array.isArray(content.parts) ? content.parts : [];
    const text = parts.map(apiPartText).filter(Boolean).join("\n\n");
    return normalizeApiMathWidgetText(text || content.text || content.result || "").replace(/\n{3,}/g, "\n\n").trim();
  }

  function extractApiFileId(value) {
    const match = String(value || "").match(/(?:file-service:\/\/|file_id[=:]|\/files\/)?(file-[A-Za-z0-9_-]+)/);
    return match ? match[1] : "";
  }

  function apiImageName(value) {
    const text = String(value || "").trim();
    const match = text.match(/图片[:：]\s*(.+)$/);
    return match ? match[1].trim() : text;
  }

  function collectApiImageRefs(message) {
    const refs = [];
    const seen = new Set();
    const add = (ref) => {
      const key = ref.url || ref.assetPointer || ref.fileId || ref.name;
      if (!key || seen.has(key)) return;
      seen.add(key);
      refs.push(ref);
    };
    const visit = (value, hint = "") => {
      if (!value) return;
      if (typeof value === "string") {
        if (/^data:image\//i.test(value) || /\/backend-api\/estuary\/content\?/i.test(value) || /^file-service:\/\/file-/i.test(value) || /\.(?:png|jpe?g|webp|gif|bmp|avif)(?:[?#]|$)/i.test(value)) {
          add({ url: value, name: apiImageName(hint || value), fileId: extractApiFileId(value) });
        }
        return;
      }
      if (typeof value !== "object") return;
      const mime = String(value.mime_type || value.mimeType || value.content_type || value.contentType || "").toLowerCase();
      const name = apiImageName(value.name || value.filename || value.file_name || value.title || hint);
      const directUrl = value.url || value.image_url || value.imageUrl || value.download_url || value.downloadUrl || value.src || value.thumbnail_url || value.thumbnailUrl;
      const assetPointer = value.asset_pointer || value.assetPointer || value.pointer;
      const fileId = value.file_id || value.fileId || extractApiFileId(assetPointer) || extractApiFileId(directUrl);
      if (mime.startsWith("image/") || directUrl || assetPointer || /\.(?:png|jpe?g|webp|gif|bmp|avif)$/i.test(name)) {
        add({ url: typeof directUrl === "object" ? directUrl.url || directUrl.href || "" : directUrl, assetPointer, fileId, name });
      }
      for (const [key, child] of Object.entries(value)) {
        if (/image|img|picture|thumbnail|asset|attachment|file|url|download/i.test(key)) visit(child, name || key);
      }
    };
    visit(message && message.content);
    visit(message && message.metadata, "metadata");
    visit(message && message.metadata && message.metadata.attachments, "attachment");
    visit(message && message.attachments, "attachment");
    return refs;
  }

  function apiImageCandidates(ref) {
    const candidates = [];
    const push = (value) => {
      if (!value) return;
      const text = String(value).replace(/&amp;/g, "&");
      if (/^https?:\/\//i.test(text) || text.startsWith("/") || text.startsWith("data:image/")) candidates.push(text);
    };
    push(ref.url);
    push(ref.assetPointer);
    const fileId = ref.fileId || extractApiFileId(ref.assetPointer) || extractApiFileId(ref.url);
    if (fileId) {
      candidates.push(`/backend-api/files/${encodeURIComponent(fileId)}/download`);
      candidates.push(`/backend-api/files/${encodeURIComponent(fileId)}/download?download=1`);
      candidates.push(`/backend-api/files/${encodeURIComponent(fileId)}/download?inline=true`);
      candidates.push(`/backend-api/files/${encodeURIComponent(fileId)}/content`);
      candidates.push(`/backend-api/estuary/content?file_id=${encodeURIComponent(fileId)}`);
    }
    return Array.from(new Set(candidates));
  }

  function appendApiInlineText(parent, text) {
    const fragment = document.createDocumentFragment();
    const pattern = /(\\\(([\s\S]+?)\\\)|\$([^$\n]+?)\$|\*\*([^*]+)\*\*|\*([^*]+)\*|`([^`]+)`)/g;
    let cursor = 0;
    let match;
    while ((match = pattern.exec(text))) {
      if (match.index > cursor) fragment.append(document.createTextNode(text.slice(cursor, match.index)));
      if (match[2] || match[3]) {
        const formula = (match[2] || match[3] || "").trim();
        const node = document.createElement("span");
        node.className = "math-inline";
        node.setAttribute("data-word-formula", formula);
        node.textContent = cleanLatexForWord(formula);
        fragment.append(node);
        cursor = pattern.lastIndex;
        continue;
      }
      const node = document.createElement(match[4] ? "strong" : match[5] ? "em" : "code");
      node.textContent = match[4] || match[5] || match[6] || "";
      fragment.append(node);
      cursor = pattern.lastIndex;
    }
    if (cursor < text.length) fragment.append(document.createTextNode(text.slice(cursor)));
    parent.append(fragment);
  }

  function appendApiMathBlock(root, formula) {
    const rawFormula = String(formula || "").trim();
    if (!rawFormula) return;
    const span = document.createElement("span");
    span.className = "math-block";
    span.setAttribute("data-word-formula", rawFormula);
    span.textContent = cleanLatexForWord(rawFormula, { preserveLines: true });
    root.appendChild(span);
  }

  function appendApiParagraph(root, text) {
    const p = document.createElement("p");
    appendApiInlineText(p, text);
    root.appendChild(p);
  }

  function appendApiTable(root, lines) {
    const table = document.createElement("table");
    lines
      .filter((line, index) => index !== 1)
      .forEach((line, rowIndex) => {
        const tr = document.createElement("tr");
        line.replace(/^\||\|$/g, "").split("|").forEach((cellText) => {
          const cell = document.createElement(rowIndex === 0 ? "th" : "td");
          cell.textContent = cellText.trim();
          tr.appendChild(cell);
        });
        table.appendChild(tr);
      });
    root.appendChild(table);
  }

  function flushApiList(root, listState) {
    if (!listState || !listState.items.length) return;
    const list = document.createElement(listState.ordered ? "ol" : "ul");
    listState.items.forEach((text) => {
      const li = document.createElement("li");
      appendApiInlineText(li, text);
      list.appendChild(li);
    });
    root.appendChild(list);
    listState.items = [];
  }

  function appendApiMarkdownAsDom(root, text) {
    const lines = String(text || "").replace(/\r\n?/g, "\n").split("\n");
    let paragraph = [];
    let listState = { ordered: false, items: [] };
    const flushParagraph = () => {
      if (!paragraph.length) return;
      appendApiParagraph(root, paragraph.join(" ").trim());
      paragraph = [];
    };
    for (let i = 0; i < lines.length; i += 1) {
      const line = lines[i];
      const trimmed = line.trim();
      if (!trimmed) {
        flushParagraph();
        flushApiList(root, listState);
        continue;
      }
      if (/^```/.test(trimmed)) {
        flushParagraph();
        flushApiList(root, listState);
        const codeLines = [];
        i += 1;
        while (i < lines.length && !/^```/.test(lines[i].trim())) {
          codeLines.push(lines[i]);
          i += 1;
        }
        const pre = document.createElement("pre");
        const code = document.createElement("code");
        code.textContent = codeLines.join("\n").replace(/\s+$/g, "");
        pre.appendChild(code);
        root.appendChild(pre);
        continue;
      }
      if (/^(?:\\\[|\$\$)\s*$/.test(trimmed)) {
        flushParagraph();
        flushApiList(root, listState);
        const endPattern = trimmed.startsWith("$$") ? /^\$\$\s*$/ : /^\\\]\s*$/;
        const formulaLines = [];
        i += 1;
        while (i < lines.length && !endPattern.test(lines[i].trim())) {
          formulaLines.push(lines[i]);
          i += 1;
        }
        appendApiMathBlock(root, formulaLines.join("\n"));
        continue;
      }
      if (/^\|.+\|$/.test(trimmed) && i + 1 < lines.length && /^\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?$/.test(lines[i + 1].trim())) {
        flushParagraph();
        flushApiList(root, listState);
        const tableLines = [trimmed, lines[i + 1].trim()];
        i += 2;
        while (i < lines.length && /^\|.+\|$/.test(lines[i].trim())) {
          tableLines.push(lines[i].trim());
          i += 1;
        }
        i -= 1;
        appendApiTable(root, tableLines);
        continue;
      }
      const heading = trimmed.match(/^(#{1,6})\s+(.+)$/);
      if (heading) {
        flushParagraph();
        flushApiList(root, listState);
        const h = document.createElement(`h${Math.min(6, heading[1].length)}`);
        h.textContent = heading[2].trim();
        root.appendChild(h);
        continue;
      }
      const blockFormula = trimmed.match(/^(?:\$\$|\\\[)([\s\S]*?)(?:\$\$|\\\])$/);
      if (blockFormula) {
        flushParagraph();
        flushApiList(root, listState);
        appendApiMathBlock(root, blockFormula[1]);
        continue;
      }
      const quote = trimmed.match(/^>\s*(.+)$/);
      if (quote) {
        flushParagraph();
        flushApiList(root, listState);
        const blockquote = document.createElement("blockquote");
        appendApiInlineText(blockquote, quote[1].trim());
        root.appendChild(blockquote);
        continue;
      }
      const list = trimmed.match(/^((?:[-*+])|\d+\.)\s+(.+)$/);
      if (list) {
        flushParagraph();
        const ordered = /\d+\./.test(list[1]);
        if (listState.items.length && listState.ordered !== ordered) flushApiList(root, listState);
        listState.ordered = ordered;
        listState.items.push(list[2].trim());
        continue;
      }
      paragraph.push(trimmed);
    }
    flushParagraph();
    flushApiList(root, listState);
  }

  function syntheticRootFromApiMessage(message, role) {
    const root = document.createElement("div");
    root.setAttribute("data-message-author-role", role);
    root.setAttribute("data-cgpt-word-api-root", "1");
    root.setAttribute("data-cgpt-word-api-recipient", apiMessageRecipient(message));
    root.setAttribute("data-cgpt-word-api-content-type", apiMessageContentType(message));
    root.setAttribute("data-cgpt-word-api-end-turn", String(message?.end_turn ?? ""));
    appendApiMarkdownAsDom(root, apiMessageText(message));
    for (const ref of collectApiImageRefs(message)) {
      const src = apiImageCandidates(ref)[0];
      if (!src) continue;
      const figure = document.createElement("figure");
      const img = document.createElement("img");
      img.alt = ref.name || (role === "user" ? "已上传的图片" : "已生成图片");
      img.src = src;
      img.setAttribute("data-word-image-src", src);
      figure.appendChild(img);
      root.appendChild(figure);
    }
    return root;
  }

  function collectMessageRecordsFromChatGptApiCache() {
    const payload = getCachedChatGptConversationPayload();
    if (!payload || !payload.mapping) return [];
    const records = orderedMessagesFromPayload(payload)
      .filter((message) => message && !apiMessageHidden(message))
      .map((message) => ({ role: message.author && message.author.role, message }))
      .filter((item) => item.role === "user" || item.role === "assistant")
      .map((item) => ({ role: item.role, root: syntheticRootFromApiMessage(item.message, item.role), source: "chatgpt-api-cache" }))
      .filter((record) => (record.root.textContent || "").trim() || record.root.querySelector("img"));
    const assistantRecords = records.filter((record) => record.role === "assistant");
    const assistantTextChars = assistantRecords.reduce((sum, record) => sum + ((record.root.textContent || "").trim().length), 0);
    const assistantImages = assistantRecords.reduce((sum, record) => sum + (record.root.querySelectorAll ? record.root.querySelectorAll("img").length : 0), 0);
    if (!assistantRecords.length || (assistantTextChars === 0 && assistantImages === 0)) return [];
    return records;
  }

  function imageKeyFromSource(source, fallback = "") {
    if (!source) return fallback;
    try {
      const url = new URL(String(source).replace(/&amp;/g, "&"), location.href);
      const id = url.searchParams.get("id") || url.searchParams.get("file_id");
      if (id) return `file:${id}`;
      return `${url.origin}${url.pathname}`;
    } catch (_error) {
      return String(source).replace(/&amp;/g, "&");
    }
  }

  function apiRecordImageKeys(records) {
    const keys = new Set();
    records.forEach((record) => {
      record.root?.querySelectorAll?.("img").forEach((img) => {
        const source = img.getAttribute("data-word-image-src") || img.getAttribute("src") || "";
        keys.add(imageKeyFromSource(source, img.getAttribute("alt") || ""));
      });
    });
    return keys;
  }

  function createSyntheticImageFigure(source, alt, role) {
    const figure = document.createElement("figure");
    const img = document.createElement("img");
    img.alt = alt || (role === "user" ? "已上传的图片" : "已生成图片");
    img.src = source;
    img.setAttribute("data-word-image-src", source);
    figure.appendChild(img);
    return figure;
  }

  function imageAccessibleLabel(img) {
    return [
      img.getAttribute("alt"),
      img.getAttribute("aria-label"),
      img.getAttribute("title"),
      img.closest("[aria-label]")?.getAttribute("aria-label"),
      img.closest("button")?.getAttribute("aria-label"),
      img.closest("a")?.getAttribute("aria-label"),
    ].filter(Boolean).join(" ");
  }

  function isProfileOrAccountImage(img) {
    if (!img) return false;
    const source = bestImageSource(img) || img.getAttribute("src") || "";
    const label = `${imageAccessibleLabel(img)} ${source}`.toLowerCase();
    return /个人资料|个人帐户|账户|账号|头像|profile|avatar|account|auth0\.com\/avatars|\/avatars\//i.test(label);
  }

  function shouldUseDomImageForApiMerge(img) {
    if (!img || !img.isConnected) return false;
    if (!img.closest("main, [role='main']")) return false;
    if (isProfileOrAccountImage(img)) return false;
    if (img.closest("nav, header, footer, aside, [data-testid*='composer']")) return false;
    const source = bestImageSource(img);
    if (!source || source.startsWith("data:image/svg")) return false;
    if (!/\/backend-api\/estuary\/content\?|^https?:\/\/[^/]+\/backend-api\/estuary\/content\?/i.test(source) && !/\.(?:png|jpe?g|webp|gif|bmp|avif)(?:[?#]|$)/i.test(source)) {
      return false;
    }
    const box = img.getBoundingClientRect ? img.getBoundingClientRect() : { width: 0, height: 0 };
    const width = Math.max(Number(img.naturalWidth || img.width || img.getAttribute("width") || 0), box.width || 0);
    const height = Math.max(Number(img.naturalHeight || img.height || img.getAttribute("height") || 0), box.height || 0);
    if (width < 60 || height < 60) return false;
    return true;
  }

  function collectVisibleDomImageAttachments() {
    const roleNodes = Array.from(document.querySelectorAll(SELECTORS.message));
    const turns = [];
    const seenRoots = new Set();
    const roleCounts = { user: 0, assistant: 0 };

    for (const roleNode of roleNodes) {
      if (isReasoningArtifact(roleNode)) continue;
      const role = roleNode.getAttribute("data-message-author-role") || "";
      if (role !== "user" && role !== "assistant") continue;
      const root = findMessageRoot(roleNode);
      if (isReasoningArtifact(root)) continue;
      if (!root || seenRoots.has(root)) continue;
      seenRoots.add(root);
      roleCounts[role] += 1;
      turns.push({ role, root, roleIndex: roleCounts[role], top: topOf(root) });
    }

    const attachments = [];
    const seenImages = new Set();
    const images = Array.from(document.querySelectorAll("main img, [role='main'] img"));
    for (const img of images) {
      if (!shouldUseDomImageForApiMerge(img)) continue;
      const source = bestImageSource(img);
      const key = imageKeyFromSource(source, imageKey(img));
      if (!key || seenImages.has(key)) continue;
      seenImages.add(key);

      const root = img.closest(SELECTORS.turn);
      let turn = root ? turns.find((item) => item.root === root || item.root.contains(img)) : null;
      if (!turn) {
        const imageTop = topOf(img);
        turn = turns
          .slice()
          .sort((a, b) => Math.abs(imageTop - a.top) - Math.abs(imageTop - b.top))[0] || null;
      }
      const role = imageKindFromAlt(img) || turn?.role || "user";
      const aria = img.closest("button")?.getAttribute("aria-label") || img.closest("a")?.getAttribute("aria-label") || "";
      const alt = img.getAttribute("alt") || apiImageName(aria) || (role === "user" ? "已上传的图片" : "已生成图片");
      attachments.push({
        role,
        roleIndex: turn && turn.role === role ? turn.roleIndex : 0,
        top: topOf(img),
        key,
        source,
        alt,
      });
    }
    return attachments.sort((a, b) => a.top - b.top);
  }

  function mergeVisibleDomImagesIntoApiRecords(apiRecords) {
    if (!apiRecords.length) return apiRecords;
    const attachments = collectVisibleDomImageAttachments();
    if (!attachments.length) return apiRecords;

    const merged = apiRecords.slice();
    const existingKeys = apiRecordImageKeys(merged);
    const apiByRoleIndex = { user: [], assistant: [] };
    merged.forEach((record) => {
      if (record.role === "user" || record.role === "assistant") apiByRoleIndex[record.role].push(record);
    });

    for (const attachment of attachments) {
      if (existingKeys.has(attachment.key)) continue;
      const target = attachment.roleIndex > 0
        ? apiByRoleIndex[attachment.role]?.[attachment.roleIndex - 1]
        : null;
      if (target && target.root) {
        target.root.appendChild(createSyntheticImageFigure(attachment.source, attachment.alt, attachment.role));
        existingKeys.add(attachment.key);
      } else {
        const root = document.createElement("div");
        root.setAttribute("data-message-author-role", attachment.role);
        root.setAttribute("data-cgpt-word-dom-image-root", "1");
        root.appendChild(createSyntheticImageFigure(attachment.source, attachment.alt, attachment.role));
        merged.push({ role: attachment.role, root, source: "visible-dom-image", imageOnly: true });
        existingKeys.add(attachment.key);
      }
    }

    return merged;
  }

  const SELECTORS = {
    message: "[data-message-author-role]",
    turn: "article, [data-testid^='conversation-turn'], [data-testid*='conversation-turn'], [class*='group/conversation-turn']",
    removeFromClone: [
      "button",
      "form",
      "textarea",
      "input",
      "select",
      "script",
      "style",
      "noscript",
      "svg",
      "canvas",
      "video",
      "audio",
      "[contenteditable='true']:not(.cm-content):not([class*='cm-content'])",
      ".sr-only",
      ".visually-hidden",
      "[class*='sr-only']",
      "[class*='visually-hidden']",
      "[class*='sticky']",
      "[class*='fixed']",
      "[class*='composer']",
      "[data-testid*='composer']",
      "[data-testid*='speech']",
      "[data-testid*='copy']",
      "[data-testid*='voice']",
      "[data-testid*='share']",
      "[data-testid*='feedback']",
      "[role='region'][aria-label*='推理']",
      "[role='region'][aria-label*='reason']",
      "[data-testid*='thinking']",
      "[data-testid*='reasoning']",
    ].join(","),
  };

  const WORD_CSS = `
    @page WordSection1 { size: 595.3pt 841.9pt; margin: 0.75cm 0.75cm 0.85cm 1cm; }
    div.WordSection1 { page: WordSection1; }
    body { font-family: "Microsoft YaHei", Arial, sans-serif; color: #111827; font-size: 10.5pt; line-height: 1.38; }
    h1 { font-size: 18pt; margin: 0 0 5pt; }
    .meta { color: #6b7280; font-size: 8.5pt; margin-bottom: 10pt; }
    .message { border-top: 1.5pt solid #9ca3af; padding-top: 10pt; margin-top: 14pt; page-break-inside: avoid; }
    .message + .message { margin-top: 18pt; }
    .role { font-weight: 700; font-size: 14pt; margin-bottom: 7pt; }
    .role.user { color: #0f766e; }
    .role.assistant { color: #1d4ed8; }
    .content { margin: 0; }
    .content div, .content span { margin: 0; }
    .content > div:empty, .content > span:empty, p:empty { display: none; }
    p { margin: 0 0 4pt; }
    ul, ol { margin: 3pt 0 5pt 0; padding: 0; list-style-type: none; }
    li { margin: 1.5pt 0; list-style-type: none; }
    pre { background: #f3f4f6; border: 1px solid #d1d5db; padding: 6pt; white-space: pre-wrap; font-family: Consolas, monospace; font-size: 8.5pt; margin: 4pt 0; }
    code { font-family: Consolas, monospace; background: #f3f4f6; padding: 1pt 3pt; }
    table { border-collapse: collapse; margin: 5pt 0; width: 100%; }
    th, td { border: 1px solid #d1d5db; padding: 4pt; vertical-align: top; }
    figure { margin: 5pt 0; page-break-inside: avoid; text-align: center; }
    img { max-width: 10cm; height: 4cm; width: auto; object-fit: contain; display: block; margin: 5pt auto; page-break-inside: avoid; }
    blockquote { border-left: 3pt solid #d1d5db; margin: 5pt 0; padding-left: 7pt; color: #374151; }
    a { color: #2563eb; text-decoration: underline; }
    .omitted-image { color: #6b7280; font-style: italic; }
    .math-inline { font-family: Cambria Math, "Times New Roman", serif; white-space: nowrap; }
    .math-boxed { border: 0.75pt solid #111827; padding: 0.5pt 3pt; display: inline-block; }
    .math-block { display: block; margin: 4pt 0; font-family: Cambria Math, "Times New Roman", serif; text-align: center; }
    .image-note { color: #6b7280; font-size: 8pt; margin-top: -2pt; text-align: center; }
  `;

  function addStyles() {
    const existingStyle = document.getElementById(STYLE_ID);
    if (existingStyle && existingStyle.dataset.cgptWordBackupBuild === SCRIPT_BUILD) return;
    if (existingStyle) existingStyle.remove();
    const style = document.createElement("style");
    style.id = STYLE_ID;
    style.dataset.cgptWordBackupBuild = SCRIPT_BUILD;
    style.textContent = `
      #${BUTTON_ID} {
        position: fixed;
        right: 18px;
        bottom: 86px;
        z-index: 2147483647;
        border: 0;
        border-radius: 8px;
        background: #0f766e;
        color: #fff;
        font: 600 14px/1.2 system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
        padding: 10px 13px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, .22);
        cursor: grab;
        touch-action: none;
        user-select: none;
      }
      #${BUTTON_ID}.cgpt-word-backup-dragging { cursor: grabbing; opacity: .86; }
      #${BUTTON_ID}:hover { background: #115e59; }
      #${BUTTON_ID}:disabled { cursor: wait; opacity: .72; }
      #${IMAGE_VIEWER_ID} {
        position: fixed;
        inset: 0;
        z-index: 2147483647;
        background: rgba(3, 7, 18, .88);
        color: #e5e7eb;
        user-select: none;
        touch-action: none;
        overflow: hidden;
        font: 13px/1.4 system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      }
      #${IMAGE_VIEWER_ID}[hidden] { display: none; }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-toolbar {
        position: absolute;
        left: 16px;
        right: 16px;
        top: 12px;
        z-index: 2;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 12px;
        pointer-events: none;
      }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-meta {
        min-width: 0;
        max-width: min(760px, calc(100vw - 112px));
        padding: 7px 10px;
        border-radius: 8px;
        background: rgba(15, 23, 42, .62);
        box-shadow: 0 8px 24px rgba(0, 0, 0, .22);
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-close {
        pointer-events: auto;
        width: 34px;
        height: 34px;
        border: 1px solid rgba(226, 232, 240, .28);
        border-radius: 8px;
        background: rgba(15, 23, 42, .72);
        color: #fff;
        font: 24px/1 system-ui, sans-serif;
        cursor: pointer;
      }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-close:hover {
        background: rgba(30, 41, 59, .9);
      }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-image {
        position: absolute;
        left: 50%;
        top: 50%;
        max-width: 94vw;
        max-height: 88vh;
        object-fit: contain;
        transform: translate(-50%, -50%) translate3d(var(--cgpt-img-x, 0px), var(--cgpt-img-y, 0px), 0) scale(var(--cgpt-img-scale, 1));
        transform-origin: center center;
        will-change: transform;
        cursor: grab;
        -webkit-user-drag: none;
        user-drag: none;
        box-shadow: 0 24px 80px rgba(0, 0, 0, .42);
      }
      #${IMAGE_VIEWER_ID}.cgpt-word-image-viewer-dragging .cgpt-word-image-viewer-image {
        cursor: grabbing;
      }
      #${IMAGE_VIEWER_ID} .cgpt-word-image-viewer-empty {
        position: absolute;
        left: 50%;
        top: 50%;
        transform: translate(-50%, -50%);
        color: #cbd5e1;
      }
      #${PANEL_ID} {
        position: fixed;
        right: 18px;
        bottom: 136px;
        z-index: 2147483647;
        width: 300px;
        border: 1px solid rgba(15, 23, 42, .14);
        border-radius: 8px;
        background: #fff;
        color: #111827;
        box-shadow: 0 18px 48px rgba(15, 23, 42, .24);
        font: 14px/1.45 system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
        padding: 14px;
        max-height: calc(100vh - 24px);
        overflow: auto;
      }
      #${PANEL_ID}.cgpt-word-backup-dragging { opacity: .96; }
      #${PANEL_ID}[hidden] { display: none; }
      #${PANEL_ID} h2 {
        margin: 0 0 10px;
        font-size: 15px;
        line-height: 1.35;
      }
      #${PANEL_ID} .cgpt-word-backup-drag-handle {
        cursor: move;
        user-select: none;
        touch-action: none;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
      }
      #${PANEL_ID} .cgpt-word-backup-drag-hint {
        color: #64748b;
        font-size: 11px;
        font-weight: 500;
        white-space: nowrap;
      }
      #${PANEL_ID} label {
        display: flex;
        align-items: center;
        gap: 8px;
        margin: 9px 0;
      }
      #${PANEL_ID} input[type="checkbox"] { width: 16px; height: 16px; }
      #${PANEL_ID} input[type="number"] {
        width: 72px;
        box-sizing: border-box;
        border: 1px solid #d1d5db;
        border-radius: 7px;
        padding: 5px 7px;
        font: 12px/1.35 ui-monospace, SFMono-Regular, Consolas, monospace;
      }
      #${PANEL_ID} textarea {
        width: 100%;
        min-height: 58px;
        box-sizing: border-box;
        border: 1px solid #d1d5db;
        border-radius: 7px;
        padding: 7px 8px;
        resize: vertical;
        font: 12px/1.35 ui-monospace, SFMono-Regular, Consolas, monospace;
      }
      .cgpt-word-backup-actions {
        display: flex;
        gap: 8px;
        justify-content: flex-end;
        margin-top: 13px;
      }
      .cgpt-word-backup-actions button {
        border: 1px solid #d1d5db;
        border-radius: 7px;
        background: #fff;
        color: #111827;
        padding: 7px 10px;
        cursor: pointer;
      }
      .cgpt-word-backup-actions button.primary {
        border-color: #0f766e;
        background: #0f766e;
        color: #fff;
        font-weight: 650;
      }
      .cgpt-word-backup-note {
        color: #6b7280;
        font-size: 12px;
        margin-top: 8px;
      }
      .cgpt-word-backup-auto-box {
        border-top: 1px solid #e5e7eb;
        margin-top: 12px;
        padding-top: 10px;
      }
      .cgpt-word-backup-auto-line {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        margin: 8px 0;
        flex-wrap: wrap;
      }
      .cgpt-word-backup-auto-line button {
        border: 1px solid #d1d5db;
        border-radius: 7px;
        background: #fff;
        color: #111827;
        padding: 6px 8px;
        cursor: pointer;
      }
      .cgpt-word-backup-status {
        color: #475569;
        font-size: 11px;
        line-height: 1.35;
        margin-top: 6px;
        word-break: break-word;
      }
      .cgpt-word-backup-build {
        color: #6b7280;
        font-size: 11px;
        margin-top: 8px;
        font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
      }
    `;
    document.head.appendChild(style);
  }

  function loadUiPositions() {
    try {
      return JSON.parse(localStorage.getItem(UI_POSITION_KEY) || "{}") || {};
    } catch (_error) {
      return {};
    }
  }

  function saveUiPosition(key, rect) {
    const positions = loadUiPositions();
    positions[key] = {
      left: Math.round(rect.left),
      top: Math.round(rect.top),
    };
    localStorage.setItem(UI_POSITION_KEY, JSON.stringify(positions));
  }

  function viewportClamp(left, top, width, height) {
    const margin = 8;
    const maxLeft = Math.max(margin, window.innerWidth - width - margin);
    const maxTop = Math.max(margin, window.innerHeight - height - margin);
    return {
      left: Math.min(Math.max(margin, left), maxLeft),
      top: Math.min(Math.max(margin, top), maxTop),
    };
  }

  function setFixedPosition(element, left, top, width, height) {
    const next = viewportClamp(left, top, width || element.offsetWidth || 300, height || element.offsetHeight || 80);
    element.style.left = `${next.left}px`;
    element.style.top = `${next.top}px`;
    element.style.right = "auto";
    element.style.bottom = "auto";
  }

  function applySavedUiPosition(element, key, fallbackSize) {
    const saved = loadUiPositions()[key];
    if (!saved || !Number.isFinite(saved.left) || !Number.isFinite(saved.top)) return false;
    setFixedPosition(element, saved.left, saved.top, fallbackSize?.width, fallbackSize?.height);
    return true;
  }

  function keepElementInViewport(element, fallbackSize) {
    if (!element || !element.isConnected || element.hidden) return;
    const rect = element.getBoundingClientRect();
    const width = rect.width || fallbackSize?.width || 300;
    const height = rect.height || fallbackSize?.height || 80;
    setFixedPosition(element, rect.left || window.innerWidth - width - 18, rect.top || window.innerHeight - height - 18, width, height);
  }

  function makeDraggable(element, key, options = {}) {
    const handle = options.handle || element;
    if (!handle) return;
    let startX = 0;
    let startY = 0;
    let startLeft = 0;
    let startTop = 0;
    let dragged = false;

    handle.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      if (options.ignoreInteractive !== false && event.target.closest?.("button, input, textarea, select, a, label")) return;
      const rect = element.getBoundingClientRect();
      if (!rect.width || !rect.height) return;
      startX = event.clientX;
      startY = event.clientY;
      startLeft = rect.left;
      startTop = rect.top;
      dragged = false;
      element.classList.add("cgpt-word-backup-dragging");
      handle.setPointerCapture?.(event.pointerId);
    });

    handle.addEventListener("pointermove", (event) => {
      if (!element.classList.contains("cgpt-word-backup-dragging")) return;
      const dx = event.clientX - startX;
      const dy = event.clientY - startY;
      if (Math.abs(dx) > 3 || Math.abs(dy) > 3) dragged = true;
      const rect = element.getBoundingClientRect();
      setFixedPosition(element, startLeft + dx, startTop + dy, rect.width, rect.height);
      event.preventDefault();
    });

    function finishDrag(event) {
      if (!element.classList.contains("cgpt-word-backup-dragging")) return;
      element.classList.remove("cgpt-word-backup-dragging");
      handle.releasePointerCapture?.(event.pointerId);
      if (dragged) {
        saveUiPosition(key, element.getBoundingClientRect());
        if (options.suppressClickAfterDrag) {
          element.dataset.cgptWordDragged = "1";
          window.setTimeout(() => delete element.dataset.cgptWordDragged, 250);
        }
        event.preventDefault();
      }
    }

    handle.addEventListener("pointerup", finishDrag);
    handle.addEventListener("pointercancel", finishDrag);
  }

  function setupDraggableUi(panel, button) {
    applySavedUiPosition(button, "button", { width: 96, height: 42 });
    applySavedUiPosition(panel, "panel", { width: 330, height: 430 });
    makeDraggable(button, "button", { suppressClickAfterDrag: true, ignoreInteractive: false });
    makeDraggable(panel, "panel", { handle: panel.querySelector(".cgpt-word-backup-drag-handle") });
    window.addEventListener("resize", () => {
      keepElementInViewport(button, { width: 96, height: 42 });
      keepElementInViewport(panel, { width: 330, height: 430 });
    });
  }

  function createUi() {
    const existingButton = document.getElementById(BUTTON_ID);
    const existingPanel = document.getElementById(PANEL_ID);
    if (existingButton && existingButton.dataset.cgptWordBackupBuild === SCRIPT_BUILD) return;
    if (existingButton) existingButton.remove();
    if (existingPanel) existingPanel.remove();
    addStyles();

    const panel = document.createElement("section");
    panel.id = PANEL_ID;
    panel.dataset.cgptWordBackupBuild = SCRIPT_BUILD;
    panel.hidden = true;
    panel.innerHTML = `
      <h2 class="cgpt-word-backup-drag-handle" title="按住这里拖动面板"><span>导出 ChatGPT 会话</span><span class="cgpt-word-backup-drag-hint">拖动</span></h2>
      <label><input type="checkbox" id="cgpt-word-user-images" checked> 插入用户发送的图片</label>
      <label><input type="checkbox" id="cgpt-word-assistant-images" checked> 插入 GPT 回复的图片</label>
      <textarea id="cgpt-word-extra-images" placeholder="可选：粘贴额外图片链接，每行一个"></textarea>
      <div class="cgpt-word-backup-note">调试版：DOCX 会直接写入自动保存文件夹，并同时写出 debug.log.txt；主按钮仍导出素材包 ZIP。</div>
      <div class="cgpt-word-backup-auto-box">
        <label><input type="checkbox" id="cgpt-word-auto-enabled"> 自动保存 DOCX</label>
        <div class="cgpt-word-backup-auto-line">
          <span>间隔分钟</span>
          <input type="number" id="cgpt-word-auto-interval" min="1" max="1440" step="1">
        </div>
        <div class="cgpt-word-backup-auto-line">
          <button type="button" id="cgpt-word-auto-folder">选择自动保存文件夹</button>
          <button type="button" id="cgpt-word-auto-now">立即自动保存</button>
          <button type="button" id="cgpt-word-auto-reset">重置卡住状态</button>
        </div>
        <div class="cgpt-word-backup-status" id="cgpt-word-auto-status"></div>
      </div>
      <div class="cgpt-word-backup-actions">
        <button type="button" id="cgpt-word-cancel">取消</button>
        <button type="button" id="cgpt-word-export-doc">Word</button>
        <button type="button" id="cgpt-word-export-docx">DOCX</button>
        <button type="button" class="primary" id="cgpt-word-export">素材包 ZIP</button>
      </div>
    `;
    panel.insertAdjacentHTML("beforeend", `<div class="cgpt-word-backup-build">build ${SCRIPT_BUILD}</div>`);

    const button = document.createElement("button");
    button.id = BUTTON_ID;
    button.dataset.cgptWordBackupBuild = SCRIPT_BUILD;
    button.type = "button";
    button.textContent = "导出会话";
    button.title = `ChatGPT Word Backup ${SCRIPT_BUILD}`;

    document.body.append(panel, button);
    setupDraggableUi(panel, button);

    button.addEventListener("click", () => {
      if (button.dataset.cgptWordDragged === "1") return;
      panel.hidden = !panel.hidden;
      if (!panel.hidden) keepElementInViewport(panel, { width: 330, height: 430 });
    });
    button.addEventListener("contextmenu", (event) => {
      if (button.dataset.cgptWordDragged === "1") return;
      event.preventDefault();
      event.stopPropagation();
      openLatestImageViewer().catch((error) => {
        console.error("[ChatGPT Word Backup] image viewer failed", error);
        alert(`图片查看器打开失败：${error.message}`);
      });
    });
    panel.querySelector("#cgpt-word-cancel").addEventListener("click", () => {
      panel.hidden = true;
    });
    panel.querySelector("#cgpt-word-export-doc").addEventListener("click", async () => {
      await exportConversation({
        includeUserImages: panel.querySelector("#cgpt-word-user-images").checked,
        includeAssistantImages: panel.querySelector("#cgpt-word-assistant-images").checked,
        extraImageUrls: panel.querySelector("#cgpt-word-extra-images").value,
      });
    });
    panel.querySelector("#cgpt-word-export").addEventListener("click", async () => {
      await exportConversationZip({
        includeUserImages: panel.querySelector("#cgpt-word-user-images").checked,
        includeAssistantImages: panel.querySelector("#cgpt-word-assistant-images").checked,
        extraImageUrls: panel.querySelector("#cgpt-word-extra-images").value,
      });
    });
    panel.querySelector("#cgpt-word-export-docx").addEventListener("click", async () => {
      await exportConversationDocx({
        includeUserImages: panel.querySelector("#cgpt-word-user-images").checked,
        includeAssistantImages: panel.querySelector("#cgpt-word-assistant-images").checked,
        extraImageUrls: panel.querySelector("#cgpt-word-extra-images").value,
      });
    });
    setupAutoSaveUi(panel);
  }

  function loadAutoConfig() {
    try {
      const saved = JSON.parse(localStorage.getItem(AUTO_CONFIG_KEY) || "{}");
      return {
        enabled: !!saved.enabled,
        intervalMinutes: clampAutoInterval(saved.intervalMinutes),
      };
    } catch (_error) {
      return { enabled: false, intervalMinutes: AUTO_DEFAULT_INTERVAL_MINUTES };
    }
  }

  function saveAutoConfig(config) {
    localStorage.setItem(AUTO_CONFIG_KEY, JSON.stringify({
      enabled: !!config.enabled,
      intervalMinutes: clampAutoInterval(config.intervalMinutes),
    }));
  }

  function clampAutoInterval(value) {
    const minutes = Math.round(Number(value) || AUTO_DEFAULT_INTERVAL_MINUTES);
    return Math.min(1440, Math.max(1, minutes));
  }

  function autoStatus(message) {
    const node = document.getElementById("cgpt-word-auto-status");
    if (node) node.textContent = message || "";
    if (message) console.info("[ChatGPT Word Backup] autosave:", message);
  }

  function readPanelExportOptions(panel) {
    return {
      includeUserImages: !!panel.querySelector("#cgpt-word-user-images")?.checked,
      includeAssistantImages: !!panel.querySelector("#cgpt-word-assistant-images")?.checked,
      extraImageUrls: panel.querySelector("#cgpt-word-extra-images")?.value || "",
    };
  }

  function setupAutoSaveUi(panel) {
    const enabledInput = panel.querySelector("#cgpt-word-auto-enabled");
    const intervalInput = panel.querySelector("#cgpt-word-auto-interval");
    const folderButton = panel.querySelector("#cgpt-word-auto-folder");
    const nowButton = panel.querySelector("#cgpt-word-auto-now");
    const resetButton = panel.querySelector("#cgpt-word-auto-reset");
    const config = loadAutoConfig();
    enabledInput.checked = config.enabled;
    intervalInput.value = String(config.intervalMinutes);

    folderButton.addEventListener("click", async () => {
      try {
        await pickAutoSaveDirectory();
        autoStatus("已选择自动保存文件夹。建议选择 D 盘中的专用目录。");
      } catch (error) {
        autoStatus(`选择文件夹失败：${error.message}`);
      }
    });

    intervalInput.addEventListener("change", () => {
      const next = { ...loadAutoConfig(), intervalMinutes: clampAutoInterval(intervalInput.value) };
      intervalInput.value = String(next.intervalMinutes);
      saveAutoConfig(next);
      if (next.enabled) startAutoSaveTimer(panel);
    });

    enabledInput.addEventListener("change", async () => {
      const next = { enabled: enabledInput.checked, intervalMinutes: clampAutoInterval(intervalInput.value) };
      saveAutoConfig(next);
      if (!next.enabled) {
        stopAutoSaveTimer();
        autoStatus("自动保存已关闭。");
        return;
      }

      try {
        await ensureAutoSaveDirectory(true);
        startAutoSaveTimer(panel);
        await runAutoSave(panel, "enabled");
      } catch (error) {
        enabledInput.checked = false;
        saveAutoConfig({ ...next, enabled: false });
        stopAutoSaveTimer();
        autoStatus(`自动保存未开启：${error.message}`);
      }
    });

    nowButton.addEventListener("click", async () => {
      try {
        await ensureAutoSaveDirectory(true);
        await runAutoSave(panel, "manual-auto-now");
      } catch (error) {
        autoStatus(`立即自动保存失败：${error.message}`);
      }
    });

    resetButton.addEventListener("click", () => {
      resetAutoSaveState("已重置自动保存状态。下一轮会重新开始。");
    });

    if (config.enabled) {
      autoStatus("自动保存已启用，等待页面稳定后开始。");
      startAutoSaveTimer(panel);
      window.setTimeout(() => runAutoSave(panel, "startup").catch((error) => autoStatus(`启动自动保存失败：${error.message}`)), 8000);
    } else {
      autoStatus("自动保存未启用。");
    }
  }

  async function openLatestImageViewer() {
    let images = collectImageViewerImages();
    if (!images.length) {
      await warmChatGptConversationPayload().catch(() => null);
      images = collectImageViewerImages();
    }
    if (!images.length) {
      alert("当前会话里没有找到可放大的图片。");
      return;
    }
    showImageViewer(images, images.length - 1);
  }

  function collectImageViewerImages() {
    const entries = [];
    const seen = new Set();

    const add = (img, order) => {
      const entry = imageViewerEntryFromImg(img, order);
      if (!entry || seen.has(entry.key)) return;
      seen.add(entry.key);
      entries.push(entry);
    };

    try {
      collectMessageRecords().forEach((record, recordIndex) => {
        Array.from(record.root?.querySelectorAll?.("img") || []).forEach((img, imageIndex) => {
          add(img, recordIndex * 1000 + imageIndex);
        });
      });
    } catch (error) {
      console.warn("[ChatGPT Word Backup] image viewer record scan failed", error);
    }

    Array.from(document.querySelectorAll("main img, [role='main'] img, img[alt='已生成图片'], img[alt='已上传的图片']"))
      .sort((a, b) => topOf(a) - topOf(b))
      .forEach((img, index) => add(img, 1000000 + index));

    return entries.sort((a, b) => a.order - b.order);
  }

  function imageViewerEntryFromImg(img, order) {
    if (!img || img.closest?.(`#${IMAGE_VIEWER_ID}`)) return null;
    if (isReasoningArtifact(img) || isProfileOrAccountImage(img)) return null;

    const source = bestImageSource(img);
    if (!source || source.startsWith("data:image/svg")) return null;

    const connected = !!img.isConnected;
    if (connected && isUiImage(img)) return null;

    const box = connected && img.getBoundingClientRect ? img.getBoundingClientRect() : { width: 0, height: 0 };
    const width = Math.max(Number(img.naturalWidth || img.width || img.getAttribute("width") || 0), box.width || 0);
    const height = Math.max(Number(img.naturalHeight || img.height || img.getAttribute("height") || 0), box.height || 0);
    if (connected && (width < 56 || height < 56)) return null;

    const key = imageKeyFromSource(source, imageKey(img));
    return {
      src: absoluteImageViewerUrl(source),
      key,
      alt: imageAccessibleLabel(img) || img.getAttribute("alt") || "ChatGPT image",
      order,
    };
  }

  function absoluteImageViewerUrl(source) {
    try {
      return new URL(String(source).replace(/&amp;/g, "&"), location.href).href;
    } catch (_error) {
      return String(source || "");
    }
  }

  function showImageViewer(images, startIndex = 0) {
    closeImageViewer();
    const overlay = document.createElement("div");
    overlay.id = IMAGE_VIEWER_ID;
    overlay.dataset.cgptWordBackupBuild = SCRIPT_BUILD;
    overlay.setAttribute("role", "dialog");
    overlay.setAttribute("aria-label", "ChatGPT 图片查看器");
    overlay.innerHTML = `
      <div class="cgpt-word-image-viewer-toolbar">
        <div class="cgpt-word-image-viewer-meta"></div>
        <button type="button" class="cgpt-word-image-viewer-close" aria-label="关闭图片查看器">×</button>
      </div>
      <img class="cgpt-word-image-viewer-image" alt="" draggable="false">
      <div class="cgpt-word-image-viewer-empty" hidden>未找到图片</div>
    `;
    document.body.appendChild(overlay);

    const controller = new AbortController();
    imageViewerState = {
      overlay,
      image: overlay.querySelector(".cgpt-word-image-viewer-image"),
      meta: overlay.querySelector(".cgpt-word-image-viewer-meta"),
      closeButton: overlay.querySelector(".cgpt-word-image-viewer-close"),
      empty: overlay.querySelector(".cgpt-word-image-viewer-empty"),
      images,
      index: Math.min(Math.max(0, startIndex), images.length - 1),
      scale: 1,
      x: 0,
      y: 0,
      raf: 0,
      dragging: false,
      pointerId: 0,
      startPointerX: 0,
      startPointerY: 0,
      startX: 0,
      startY: 0,
      controller,
    };

    overlay.addEventListener("wheel", handleImageViewerWheel, { passive: false, signal: controller.signal });
    overlay.addEventListener("pointerdown", handleImageViewerPointerDown, { signal: controller.signal });
    overlay.addEventListener("pointermove", handleImageViewerPointerMove, { signal: controller.signal });
    overlay.addEventListener("pointerup", handleImageViewerPointerUp, { signal: controller.signal });
    overlay.addEventListener("pointercancel", handleImageViewerPointerUp, { signal: controller.signal });
    overlay.addEventListener("contextmenu", handleImageViewerContextMenu, { signal: controller.signal });
    overlay.addEventListener("dblclick", resetImageViewerTransform, { signal: controller.signal });
    imageViewerState.closeButton.addEventListener("click", closeImageViewer, { signal: controller.signal });
    document.addEventListener("keydown", handleImageViewerKeydown, { signal: controller.signal });

    renderImageViewerImage();
  }

  function renderImageViewerImage() {
    const state = imageViewerState;
    if (!state) return;
    const item = state.images[state.index];
    if (!item) {
      state.image.hidden = true;
      state.empty.hidden = false;
      state.meta.textContent = "未找到图片";
      return;
    }

    state.image.hidden = false;
    state.empty.hidden = true;
    state.image.alt = item.alt || "ChatGPT image";
    state.image.src = item.src;
    state.meta.textContent = `${state.index + 1}/${state.images.length} · ${item.alt || "ChatGPT image"}`;
    resetImageViewerTransform();
    preloadImageViewerNeighbors();
  }

  function clampImageViewerScale(value) {
    return Math.min(12, Math.max(0.12, value));
  }

  function resetImageViewerTransform() {
    const state = imageViewerState;
    if (!state) return;
    state.scale = 1;
    state.x = 0;
    state.y = 0;
    scheduleImageViewerTransform();
  }

  function scheduleImageViewerTransform() {
    const state = imageViewerState;
    if (!state || state.raf) return;
    state.raf = requestAnimationFrame(() => {
      state.raf = 0;
      state.image.style.setProperty("--cgpt-img-scale", String(state.scale));
      state.image.style.setProperty("--cgpt-img-x", `${Math.round(state.x)}px`);
      state.image.style.setProperty("--cgpt-img-y", `${Math.round(state.y)}px`);
    });
  }

  function switchImageViewerImage(delta) {
    const state = imageViewerState;
    if (!state || state.images.length < 2) return;
    state.index = (state.index + delta + state.images.length) % state.images.length;
    renderImageViewerImage();
  }

  function handleImageViewerWheel(event) {
    const state = imageViewerState;
    if (!state) return;
    event.preventDefault();
    const oldScale = state.scale;
    const nextScale = clampImageViewerScale(oldScale * Math.exp(-event.deltaY * 0.0014));
    if (Math.abs(nextScale - oldScale) < 0.001) return;

    const factor = nextScale / oldScale;
    const relX = event.clientX - window.innerWidth / 2;
    const relY = event.clientY - window.innerHeight / 2;
    state.x = relX - (relX - state.x) * factor;
    state.y = relY - (relY - state.y) * factor;
    state.scale = nextScale;
    scheduleImageViewerTransform();
  }

  function handleImageViewerPointerDown(event) {
    const state = imageViewerState;
    if (!state || event.button !== 0) return;
    if (event.target.closest?.(".cgpt-word-image-viewer-close, .cgpt-word-image-viewer-toolbar")) return;
    event.preventDefault();
    state.dragging = true;
    state.pointerId = event.pointerId;
    state.startPointerX = event.clientX;
    state.startPointerY = event.clientY;
    state.startX = state.x;
    state.startY = state.y;
    state.overlay.classList.add("cgpt-word-image-viewer-dragging");
    state.overlay.setPointerCapture?.(event.pointerId);
  }

  function handleImageViewerPointerMove(event) {
    const state = imageViewerState;
    if (!state || !state.dragging || event.pointerId !== state.pointerId) return;
    event.preventDefault();
    state.x = state.startX + event.clientX - state.startPointerX;
    state.y = state.startY + event.clientY - state.startPointerY;
    scheduleImageViewerTransform();
  }

  function handleImageViewerPointerUp(event) {
    const state = imageViewerState;
    if (!state || !state.dragging || event.pointerId !== state.pointerId) return;
    state.dragging = false;
    state.overlay.classList.remove("cgpt-word-image-viewer-dragging");
    state.overlay.releasePointerCapture?.(event.pointerId);
  }

  function handleImageViewerContextMenu(event) {
    event.preventDefault();
    closeImageViewer();
  }

  function handleImageViewerKeydown(event) {
    if (!imageViewerState) return;
    if (event.key === "Escape") {
      event.preventDefault();
      closeImageViewer();
      return;
    }
    if (event.key === "ArrowLeft") {
      event.preventDefault();
      switchImageViewerImage(-1);
      return;
    }
    if (event.key === "ArrowRight") {
      event.preventDefault();
      switchImageViewerImage(1);
      return;
    }
    if (event.key === "0") {
      event.preventDefault();
      resetImageViewerTransform();
    }
  }

  function preloadImageViewerNeighbors() {
    const state = imageViewerState;
    if (!state || state.images.length < 2) return;
    [-1, 1].forEach((delta) => {
      const item = state.images[(state.index + delta + state.images.length) % state.images.length];
      if (!item || item.preloaded) return;
      item.preloaded = true;
      const image = new Image();
      image.decoding = "async";
      image.src = item.src;
    });
  }

  function closeImageViewer() {
    const state = imageViewerState;
    if (!state) return;
    if (state.raf) cancelAnimationFrame(state.raf);
    try { state.controller.abort(); } catch (_error) {}
    state.overlay.remove();
    imageViewerState = null;
  }

  function startAutoSaveTimer(panel) {
    stopAutoSaveTimer();
    const config = loadAutoConfig();
    if (!config.enabled) return;
    const intervalMs = clampAutoInterval(config.intervalMinutes) * 60 * 1000;
    autoSaveTimer = window.setInterval(() => {
      runAutoSave(panel, "interval").catch((error) => autoStatus(`定时保存失败：${error.message}`));
    }, intervalMs);
    autoStatus(`自动保存已开启：每 ${clampAutoInterval(config.intervalMinutes)} 分钟保存一次。`);
  }

  function stopAutoSaveTimer() {
    if (autoSaveTimer) window.clearInterval(autoSaveTimer);
    autoSaveTimer = null;
  }

  function openAutoDb() {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(AUTO_DB_NAME, 1);
      request.onupgradeneeded = () => request.result.createObjectStore(AUTO_DB_STORE);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error("indexedDB open failed"));
    });
  }

  async function getStoredAutoDirectory() {
    const db = await openAutoDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(AUTO_DB_STORE, "readonly");
      const request = tx.objectStore(AUTO_DB_STORE).get(AUTO_DIR_KEY);
      request.onsuccess = () => resolve(request.result || null);
      request.onerror = () => reject(request.error || new Error("directory read failed"));
      tx.oncomplete = () => db.close();
      tx.onerror = () => {
        db.close();
        reject(tx.error || new Error("directory transaction failed"));
      };
    });
  }

  async function storeAutoDirectory(handle) {
    const db = await openAutoDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(AUTO_DB_STORE, "readwrite");
      tx.objectStore(AUTO_DB_STORE).put(handle, AUTO_DIR_KEY);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        reject(tx.error || new Error("directory store failed"));
      };
    });
  }

  async function hasDirectoryPermission(handle, requestPermission) {
    if (!handle) return false;
    const options = { mode: "readwrite" };
    if (await handle.queryPermission(options) === "granted") return true;
    if (requestPermission && await handle.requestPermission(options) === "granted") return true;
    return false;
  }

  async function pickAutoSaveDirectory() {
    const pickerWindow = window.showDirectoryPicker
      ? window
      : (typeof unsafeWindow !== "undefined" && unsafeWindow.showDirectoryPicker ? unsafeWindow : null);
    if (!pickerWindow) {
      throw new Error("当前浏览器不支持直接写入文件夹，请使用新版 Edge/Chrome。");
    }
    const handle = await pickerWindow.showDirectoryPicker({ mode: "readwrite", id: "cgpt-word-auto-backup" });
    if (!await hasDirectoryPermission(handle, true)) throw new Error("没有文件夹写入权限。");
    await storeAutoDirectory(handle);
    return handle;
  }

  async function ensureAutoSaveDirectory(allowPrompt) {
    let handle = await getStoredAutoDirectory().catch(() => null);
    if (handle && await hasDirectoryPermission(handle, allowPrompt)) return handle;
    if (!allowPrompt) throw new Error("自动保存目录未授权，需要点“选择自动保存文件夹”。");
    handle = await pickAutoSaveDirectory();
    return handle;
  }

  function conversationKey() {
    return location.href.replace(/[?#].*$/, "");
  }

  function conversationIdForFile() {
    const match = location.pathname.match(/\/c\/([^/?#]+)/);
    if (match) return match[1].slice(0, 12);
    let hash = 0;
    for (const ch of conversationKey()) hash = ((hash << 5) - hash + ch.charCodeAt(0)) | 0;
    return Math.abs(hash).toString(36);
  }

  function autoStatsKey() {
    return `${AUTO_STATS_KEY_PREFIX}${conversationKey()}`;
  }

  function loadAutoStats() {
    try {
      return JSON.parse(localStorage.getItem(autoStatsKey()) || "null");
    } catch (_error) {
      return null;
    }
  }

  function saveAutoStats(stats) {
    localStorage.setItem(autoStatsKey(), JSON.stringify(stats));
  }

  function liveExportStats(records) {
    let textChars = 0;
    let imageNodes = 0;
    for (const record of records) {
      textChars += (record.root?.innerText || record.root?.textContent || "").trim().length;
      imageNodes += record.root?.querySelectorAll?.("img, picture, canvas")?.length || 0;
    }
    return { messageCount: records.length, textChars, imageNodes };
  }

  async function waitForExportStability(runtime = {}) {
    await warmChatGptConversationPayload();
    let previous = null;
    let stableCount = 0;
    for (let attempt = 0; attempt < 6; attempt += 1) {
      assertAutoRunActive(runtime);
      await yieldToBrowser();
      const records = collectMessageRecords();
      const current = liveExportStats(records);
      if (
        previous &&
        current.messageCount === previous.messageCount &&
        current.textChars === previous.textChars &&
        current.imageNodes === previous.imageNodes
      ) {
        stableCount += 1;
        if (stableCount >= 1) return current;
      } else {
        stableCount = 0;
      }
      previous = current;
      await sleep(500);
    }
    return previous || { messageCount: 0, textChars: 0, imageNodes: 0 };
  }

  function sleep(ms) {
    return new Promise((resolve) => window.setTimeout(resolve, ms));
  }

  function yieldToBrowser() {
    return new Promise((resolve) => window.setTimeout(resolve, 0));
  }

  function assertAutoRunActive(runtime = {}) {
    if (runtime.signal?.aborted) throw new Error("自动保存已取消。");
    if (runtime.runToken && runtime.runToken !== autoSaveRunToken) throw new Error("自动保存已取消。");
  }

  function withTimeout(promise, ms, message, onTimeout) {
    let timer = null;
    return new Promise((resolve, reject) => {
      timer = window.setTimeout(() => {
        try { if (onTimeout) onTimeout(); } catch (_error) {}
        reject(new Error(message));
      }, ms);
      Promise.resolve(promise).then(
        (value) => {
          window.clearTimeout(timer);
          resolve(value);
        },
        (error) => {
          window.clearTimeout(timer);
          reject(error);
        }
      );
    });
  }

  function resetAutoSaveState(message) {
    autoSaveRunToken += 1;
    if (autoSaveAbortController) {
      try { autoSaveAbortController.abort(); } catch (_error) {}
    }
    autoSaveBusy = false;
    autoSaveBusySince = 0;
    autoSaveAbortController = null;
    if (message) autoStatus(message);
  }

  function autoDocxFileName(title) {
    return `${fileNameSafe(title)}-${conversationIdForFile()}.autosave.docx`;
  }

  function monthFolderName(date = new Date()) {
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
  }

  function documentTitleWithoutBrand() {
    return document.title.replace(/\s*[-|]\s*ChatGPT\s*$/i, "").trim();
  }

  function splitProjectConversationTitleFromDocument() {
    const title = documentTitleWithoutBrand();
    if (!title || /^chatgpt$/i.test(title)) return null;
    if (!/\/g\/[^/]+\/c\//.test(location.pathname)) return null;
    const parts = title.split(/\s+-\s+/).map((part) => part.trim()).filter(Boolean);
    if (parts.length < 2) return null;
    return {
      project: parts[0],
      conversation: parts.slice(1).join(" - "),
    };
  }

  function projectNameFromDom() {
    const projectPath = (location.pathname.match(/^(\/g\/[^/]+)\/c\//) || [])[1];
    if (!projectPath) return "";

    const links = Array.from(document.querySelectorAll("a[href*='/project']"));
    for (const link of links) {
      let path = "";
      try {
        path = new URL(link.getAttribute("href") || "", location.href).pathname;
      } catch (_error) {}
      if (path !== `${projectPath}/project`) continue;

      const label = link.getAttribute("aria-label") || link.getAttribute("title") || "";
      const labelMatch = label.match(/打开[“"](.+?)[”"]项目/);
      if (labelMatch && labelMatch[1].trim()) return labelMatch[1].trim();

      const text = (link.textContent || "").replace(/\s+/g, " ").trim();
      const textMatch = text.match(/打开[“"](.+?)[”"]项目/) || text.match(/隐藏聊天\s+(.+?)\s+打开/) || text.match(/显示聊天\s+(.+?)\s+打开/);
      if (textMatch && textMatch[1].trim()) return textMatch[1].trim();
      if (text && !/默认颜色|文件夹|隐藏聊天|显示聊天|打开/.test(text)) return text;
    }

    return splitProjectConversationTitleFromDocument()?.project || "";
  }

  function conversationTitleFromDom() {
    const conversationId = conversationIdFromLocation();
    if (!conversationId) return "";
    const links = Array.from(document.querySelectorAll(`a[href*="/c/${conversationId}"]`));
    for (const link of links) {
      const values = [
        link.getAttribute("aria-label"),
        link.getAttribute("title"),
        link.textContent,
      ].filter(Boolean).map((value) => String(value).replace(/\s+/g, " ").trim());

      for (const value of values) {
        const projectChat = value.match(/^(.+?)\s+—\s+项目\s+.+?\s+中的聊天/);
        if (projectChat && projectChat[1].trim()) return projectChat[1].trim();

        const optionTitle = value.match(/打开[“"](.+?)[”"]的对话选项/);
        if (optionTitle && optionTitle[1].trim()) return optionTitle[1].trim();

        const beforeButtonText = value.match(/^(.+?)\s*打开[“"]/);
        if (beforeButtonText && beforeButtonText[1].trim()) return beforeButtonText[1].trim();

        if (value && !/项目|打开|隐藏聊天|显示聊天|控制|Ctrl|Shift/i.test(value)) return value;
      }
    }
    return "";
  }

  function projectFolderNameForSave() {
    const project = projectNameFromDom();
    const conversation = getConversationTitle();
    if (!project || project === conversation) return "";
    return fileNameSafe(project);
  }

  async function autoSaveTargetFolder(directoryHandle) {
    const month = monthFolderName();
    const monthHandle = await directoryHandle.getDirectoryHandle(month, { create: true });
    const project = projectFolderNameForSave();
    if (!project) return { handle: monthHandle, path: month, month, project: "" };
    const projectHandle = await monthHandle.getDirectoryHandle(project, { create: true });
    return { handle: projectHandle, path: `${month}/${project}`, month, project };
  }

  function shouldSkipAutoOverwrite(previous, current) {
    if (!previous) return "";
    if (current.messageCount < previous.messageCount) {
      return `消息数变少 ${current.messageCount}/${previous.messageCount}`;
    }
    if (previous.textChars > 300 && current.textChars < previous.textChars * 0.92) {
      return `文本量疑似未加载完整 ${current.textChars}/${previous.textChars}`;
    }
    if (previous.documentXmlChars > 2000 && current.documentXmlChars < previous.documentXmlChars * 0.92) {
      return `DOCX 内容量疑似变少 ${current.documentXmlChars}/${previous.documentXmlChars}`;
    }
    if (previous.imageCount > 0 && current.imageCount < previous.imageCount) {
      return `图片数疑似未加载完整 ${current.imageCount}/${previous.imageCount}`;
    }
    return "";
  }

  async function runAutoSave(panel, reason) {
    if (autoSaveBusy) {
      const elapsed = autoSaveBusySince ? Date.now() - autoSaveBusySince : 0;
      if (elapsed > AUTO_LOCK_STALE_MS) {
        resetAutoSaveState("检测到上一轮自动保存超时，已自动重置并开始新一轮。");
      } else {
        autoStatus(`上一轮自动保存仍在进行，本轮跳过（已运行 ${Math.max(1, Math.round(elapsed / 1000))} 秒）。长时间不动可点“重置卡住状态”。`);
        return;
      }
    }

    autoSaveBusy = true;
    autoSaveBusySince = Date.now();
    const runToken = autoSaveRunToken + 1;
    autoSaveRunToken = runToken;
    autoSaveAbortController = new AbortController();
    const runtime = { runToken, signal: autoSaveAbortController.signal, autoMode: true, embeddedImages: 0 };

    try {
      await withTimeout(
        runAutoSaveCore(panel, reason, runtime),
        AUTO_RUN_TIMEOUT_MS,
        `自动保存超过 ${Math.round(AUTO_RUN_TIMEOUT_MS / 1000)} 秒，已取消本轮以避免页面卡死。`,
        () => {
          if (autoSaveAbortController) autoSaveAbortController.abort();
        }
      );
    } catch (error) {
      autoStatus(`自动保存失败：${error.message}`);
      throw error;
    } finally {
      if (runToken === autoSaveRunToken) {
        autoSaveBusy = false;
        autoSaveBusySince = 0;
        autoSaveAbortController = null;
      }
    }
  }

  async function runAutoSaveCore(panel, reason, runtime) {
    const config = loadAutoConfig();
    if (!config.enabled && reason !== "manual-auto-now") return;

    autoStatus("等待页面内容稳定...");
    await waitForExportStability(runtime);
    assertAutoRunActive(runtime);

    const directoryHandle = await ensureAutoSaveDirectory(reason === "enabled" || reason === "manual-auto-now");
    assertAutoRunActive(runtime);

    const options = readPanelExportOptions(panel);
    const payload = await buildDocxExportPayload(options, runtime);
    assertAutoRunActive(runtime);

    const previous = loadAutoStats();
    const skipReason = shouldSkipAutoOverwrite(previous, payload.summary);
    if (skipReason) {
      autoStatus(`本次未覆盖：${skipReason}。保留上一次自动备份。`);
      console.warn("[ChatGPT Word Backup] autosave skipped", { reason: skipReason, previous, current: payload.summary });
      return;
    }

    await yieldToBrowser();
    assertAutoRunActive(runtime);

    const targetFolder = await autoSaveTargetFolder(directoryHandle);
    const filename = autoDocxFileName(payload.title);
    const fileHandle = await targetFolder.handle.getFileHandle(filename, { create: true });
    await writeZipFileToHandle(fileHandle, payload.files, null, runtime);
    saveAutoStats({ ...payload.summary, savedAt: new Date().toISOString(), filename, month: targetFolder.month, project: targetFolder.project, folder: targetFolder.path });
    autoStatus(`已自动保存：${targetFolder.path}/${filename}`);
  }



  function debugNow() {
    return new Date().toISOString();
  }

  function debugFileTimestamp(date = new Date()) {
    const pad = (value) => String(value).padStart(2, "0");
    return `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}-${pad(date.getHours())}${pad(date.getMinutes())}${pad(date.getSeconds())}`;
  }

  function memorySummary() {
    const memory = performance && performance.memory ? performance.memory : null;
    if (!memory) return "memory=unavailable";
    const mb = (value) => `${Math.round(value / 1024 / 1024)}MB`;
    return `memory used=${mb(memory.usedJSHeapSize)} total=${mb(memory.totalJSHeapSize)} limit=${mb(memory.jsHeapSizeLimit)}`;
  }

  function createDebugLogger(scope = "docx") {
    const lines = [];
    const startedAt = Date.now();
    const push = (level, message, detail) => {
      let suffix = "";
      if (detail !== undefined) {
        try {
          suffix = ` ${JSON.stringify(detail, (key, value) => {
            if (value instanceof Error) return { name: value.name, message: value.message, stack: value.stack };
            if (value && value.nodeType) return `[DOM ${value.nodeName || "node"}]`;
            if (typeof value === "string" && value.length > 500) return `${value.slice(0, 500)}...[truncated ${value.length}]`;
            return value;
          })}`;
        } catch (error) {
          suffix = ` ${String(detail)}`;
        }
      }
      const line = `[${debugNow()}] [${level}] [${scope}] +${Date.now() - startedAt}ms ${message}${suffix}`;
      lines.push(line);
      const consoleFn = level === "ERROR" ? console.error : level === "WARN" ? console.warn : console.info;
      consoleFn.call(console, `[ChatGPT Word Backup ${scope}] ${message}`, detail || "");
    };
    return {
      info: (message, detail) => push("INFO", message, detail),
      warn: (message, detail) => push("WARN", message, detail),
      error: (message, detail) => push("ERROR", message, detail),
      text: () => lines.join("\n") + "\n",
      count: () => lines.length,
    };
  }

  async function writeDebugLogToAutoFolder(logger, title, reason = "docx") {
    if (!logger) return "";
    const directoryHandle = await ensureAutoSaveDirectory(true);
    const targetFolder = await autoSaveTargetFolder(directoryHandle);
    const filename = `${fileNameSafe(title || getConversationTitle())}-${conversationIdForFile()}-${debugFileTimestamp()}.${reason}.debug.log.txt`;
    const fileHandle = await targetFolder.handle.getFileHandle(filename, { create: true });
    const writable = await fileHandle.createWritable();
    const header = [
      `ChatGPT Conversation Word Backup debug log`,
      `build=${SCRIPT_BUILD}`,
      `url=${location.href}`,
      `userAgent=${navigator.userAgent}`,
      `savedAt=${debugNow()}`,
      `${memorySummary()}`,
      "",
    ].join("\n");
    try {
      await writable.write(new Blob([header, logger.text()], { type: "text/plain;charset=utf-8" }));
      await writable.close();
    } catch (error) {
      try { await writable.abort(); } catch (_abortError) {}
      throw error;
    }
    return `${targetFolder.path}/${filename}`;
  }

  function htmlEscape(value) {
    return String(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function fileNameSafe(value) {
    return String(value || "")
      .replace(/[\\/:*?"<>|]+/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 80) || "ChatGPT 会话备份";
  }

  function getConversationTitle() {
    const domConversationTitle = conversationTitleFromDom();
    if (domConversationTitle) return domConversationTitle;

    const projectSplit = splitProjectConversationTitleFromDocument();
    if (projectSplit?.conversation) return projectSplit.conversation;

    const cachedPayload = getCachedChatGptConversationPayload();
    const apiTitle = (cachedPayload && cachedPayload.title || "").trim();
    if (apiTitle && !/^chatgpt$/i.test(apiTitle) && apiTitle !== projectNameFromDom()) return apiTitle;

    const title = documentTitleWithoutBrand();
    if (title && !/^chatgpt$/i.test(title)) return title;

    const firstUser = document.querySelector(`${SELECTORS.message}[data-message-author-role="user"]`);
    const text = firstUser ? firstUser.innerText.trim().replace(/\s+/g, " ") : "";
    return text ? text.slice(0, 60) : "ChatGPT 会话备份";
  }

  function roleLabel(role) {
    if (role === "user") return "用户说";
    if (role === "assistant") return "GPT说";
    return role || "消息";
  }

  function normalizeMath(root) {
    root.querySelectorAll(".katex").forEach((node) => {
      const tex = extractLatexFromKatex(node);
      if (!tex) return;

      const replacement = document.createElement("span");
      const isBlock = !!node.closest(".katex-display, [class*='katex-display']");
      replacement.className = isBlock ? "math-block" : "math-inline";
      if (/\\boxed\s*\{/.test(tex)) replacement.classList.add("math-boxed");
      replacement.setAttribute("data-word-formula", tex);
      replacement.textContent = cleanLatexForWord(tex, { preserveLines: isBlock });
      node.replaceWith(replacement);
    });

    normalizeLatexTextNodes(root);
  }

  function extractLatexFromKatex(node) {
    const annotation = node.querySelector('annotation[encoding="application/x-tex"], annotation[encoding="application/x-tex; mode=display"]');
    if (annotation && annotation.textContent.trim()) return annotation.textContent.trim();

    const math = node.querySelector("math");
    const altText = math && (math.getAttribute("alttext") || math.getAttribute("altText"));
    if (altText && altText.trim()) return altText.trim();

    const html = node.querySelector(".katex-html");
    if (html && html.textContent.trim()) return html.textContent.trim();

    const clone = node.cloneNode(true);
    clone.querySelectorAll(".katex-mathml, math, annotation").forEach((child) => child.remove());
    const visible = clone.textContent.trim();
    return visible || node.textContent.trim();
  }

  function normalizeLatexTextNodes(root) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);

    for (const textNode of nodes) {
      const text = textNode.nodeValue;
      if (!text || !/\\|\$\$?/.test(text)) continue;

      const fragment = document.createDocumentFragment();
      let cursor = 0;
      const pattern = /\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)|\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$/g;
      let match;
      while ((match = pattern.exec(text))) {
        if (match.index > cursor) fragment.append(document.createTextNode(text.slice(cursor, match.index)));
        const span = document.createElement("span");
        const blockFormula = match[1] || match[3];
        const rawFormula = blockFormula || match[2] || match[4];
        span.className = blockFormula ? "math-block" : "math-inline";
        span.setAttribute("data-word-formula", rawFormula);
        span.textContent = cleanLatexForWord(rawFormula, { preserveLines: !!blockFormula });
        fragment.append(span);
        cursor = pattern.lastIndex;
      }

      if (cursor === 0) {
        textNode.nodeValue = cleanLatexForWord(text);
      } else {
        if (cursor < text.length) fragment.append(document.createTextNode(text.slice(cursor)));
        textNode.replaceWith(fragment);
      }
    }
  }

  function cleanLatexForWord(value, options = {}) {
    const preserveLines = !!options.preserveLines;
    let text = String(value || "")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/\\begin\{(?:aligned|array|matrix|cases)\}/g, "")
      .replace(/\\end\{(?:aligned|array|matrix|cases)\}/g, "")
      .replace(/\\\\/g, "\n")
      .replace(/\\boxed\s*\{([^{}]*)\}/g, "$1")
      .replace(/\\boxed\s*([A-Za-z0-9\u4e00-\u9fa5]+)/g, "$1")
      .replace(/\\operatorname\{([^{}]*)\}/g, "$1")
      .replace(/\\text\{([^{}]*)\}/g, "$1")
      .replace(/\\mathrm\{([^{}]*)\}/g, "$1")
      .replace(/\\sqrt\{([^{}]+)\}/g, "√($1)")
      .replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, "($1)/($2)")
      .replace(/([A-Za-z0-9]+)_\{([^{}]+)\}/g, "$1($2)")
      .replace(/([A-Za-z0-9]+)_([A-Za-z0-9]+)/g, "$1($2)")
      .replace(/\^\{([^{}]+)\}/g, "^($1)")
      .replace(/\^([A-Za-z0-9+\-]+)/g, "^$1")
      .replace(/\\left|\\right/g, "")
      .replace(/\\times/g, "×")
      .replace(/\\cdot/g, "·")
      .replace(/\\leq/g, "≤")
      .replace(/\\geq/g, "≥")
      .replace(/\\neq/g, "≠")
      .replace(/\\approx/g, "≈")
      .replace(/\\to/g, "→")
      .replace(/\\rightarrow/g, "→")
      .replace(/\\infty/g, "∞")
      .replace(/\\sum/g, "Σ")
      .replace(/\\\s+/g, " ")
      .replace(/\\([a-zA-Z]+)/g, "$1")
      .replace(/\$\$/g, "")
      .replace(/\$/g, "")
      .replace(/[{}]/g, "")
      .replace(/[ \t]*([=+×·<>≤≥≈→])\s*/g, " $1 ");

    if (preserveLines) {
      return text
        .replace(/[ \t]*\n[ \t]*/g, "\n")
        .replace(/[ \t]{2,}/g, " ")
        .trim();
    }

    return text.replace(/\s+/g, " ").trim();
  }

  function cleanFormulaHtml(html) {
    return removeEmptyListHtml(removeMarkerOnlyHtml(String(html || "")))
      .replace(/\\\[([\s\S]*?)\\\]/g, (_match, formula) => {
        const rawFormula = stripHtml(formula);
        return `<span class="math-block" data-word-formula="${htmlEscape(rawFormula)}">${htmlEscape(cleanLatexForWord(rawFormula, { preserveLines: true }))}</span>`;
      })
      .replace(/\\\(([\s\S]*?)\\\)/g, (_match, formula) => {
        const rawFormula = stripHtml(formula);
        return `<span class="math-inline" data-word-formula="${htmlEscape(rawFormula)}">${htmlEscape(cleanLatexForWord(rawFormula))}</span>`;
      })
      .replace(/\$\$([\s\S]*?)\$\$/g, (_match, formula) => {
        const rawFormula = stripHtml(formula);
        return `<span class="math-block" data-word-formula="${htmlEscape(rawFormula)}">${htmlEscape(cleanLatexForWord(rawFormula, { preserveLines: true }))}</span>`;
      })
      .replace(/\$([^$<>\n]+?)\$/g, (_match, formula) => {
        const rawFormula = stripHtml(formula);
        return `<span class="math-inline" data-word-formula="${htmlEscape(rawFormula)}">${htmlEscape(cleanLatexForWord(rawFormula))}</span>`;
      })
      .replace(/\\boxed\s*\{([^{}<>]*)\}/g, (_match, formula) => {
        const rawFormula = `\\boxed{${stripHtml(formula)}}`;
        return `<span class="math-inline math-boxed" data-word-formula="${htmlEscape(rawFormula)}">${htmlEscape(cleanLatexForWord(formula))}</span>`;
      })
      .replace(/\\\s+/g, " ");
  }

  function removeEmptyListHtml(html) {
    let output = html;
    const emptyBlock = "(?:\\s|&nbsp;|<br\\s*\\/?>|<p[^>]*>\\s*<\\/p>|<div[^>]*>\\s*<\\/div>|<span[^>]*>\\s*<\\/span>)*";
    const emptyLi = new RegExp(`<li[^>]*>${emptyBlock}<\\/li>`, "gi");
    const emptyList = new RegExp(`<([uo]l)[^>]*>${emptyBlock}<\\/\\1>`, "gi");

    for (let i = 0; i < 8; i += 1) {
      const next = output.replace(emptyLi, "").replace(emptyList, "");
      if (next === output) break;
      output = next;
    }
    return output;
  }

  function removeMarkerOnlyHtml(html) {
    const marker = "[\\s\\u00a0\\u2022\\u25cf\\u25e6\\u25aa\\u25ab\\u2023\\u2219\\uf0b7•·‣◦▪▫●\\-–—☐☑☒□✓✔]*";
    const blockTags = "p|div|li";
    let output = html;
    const blockPattern = new RegExp(`<(${blockTags})([^>]*)>${marker}<\\/\\1>`, "gi");
    const brPattern = new RegExp(`${marker}<br\\s*\\/?>`, "gi");

    for (let i = 0; i < 4; i += 1) {
      const next = output.replace(blockPattern, "").replace(brPattern, "");
      if (next === output) break;
      output = next;
    }
    return output;
  }

  function stripHtml(value) {
    const holder = document.createElement("div");
    holder.innerHTML = String(value || "");
    return holder.textContent || "";
  }

  function shouldIncludeImages(role, options) {
    if (role === "user") return options.includeUserImages;
    if (role === "assistant") return options.includeAssistantImages;
    return options.includeAssistantImages;
  }

  function hasClassLike(node, name) {
    if (!node || !node.classList) return false;
    return Array.from(node.classList).some((className) => className === name || className.includes(name));
  }

  function isGenericCodeBlockElement(node) {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) return false;
    const tag = node.tagName.toLowerCase();
    if (tag === "pre") return true;
    if (hasClassLike(node, "cm-content")) return true;
    if (tag === "code" && (/\n/.test(node.textContent || "") || isLikelyBlockCode(node))) return true;
    if (isLikelyBlockCode(node) && node.querySelector("code, .cm-line, [class*='cm-line']")) return true;
    return false;
  }

  function isInsideCodeBlock(node) {
    return !!(node && node.closest && node.closest("pre, code, .cm-content, [class*='cm-content'], [data-word-code-block='1']"));
  }

  function isLikelyBlockCode(node) {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) return false;
    const className = node.getAttribute("class") || "";
    const dataLanguage = node.getAttribute("data-language") || node.getAttribute("data-highlight-language") || "";
    return !!(
      dataLanguage ||
      /\bhljs\b|language-|whitespace-pre|syntax-highlighter|code-block|codeblock|cm-content|overflow-y-auto/.test(className) ||
      node.closest("[data-language], [data-highlight-language], [class*='code-block'], [class*='codeblock'], [class*='syntax-highlighter']")
    );
  }

  function structuralCodeText(node, root = node) {
    if (!node) return "";
    if (node.nodeType === Node.TEXT_NODE) return node.nodeValue || "";
    if (node.nodeType !== Node.ELEMENT_NODE) return "";

    const tag = node.tagName.toLowerCase();
    if (tag === "br") return "\n";

    const isLine = node !== root && (
      hasClassLike(node, "cm-line") ||
      node.hasAttribute("data-line") ||
      node.getAttribute("role") === "row"
    );
    const isBlock = node !== root && ["div", "p", "li", "tr"].includes(tag);
    const text = Array.from(node.childNodes).map((child) => structuralCodeText(child, root)).join("");
    if ((isLine || isBlock) && text && !text.endsWith("\n")) return `${text}\n`;
    return text;
  }

  function codeTextFromElement(node) {
    if (!node) return "";

    const codeMirrorLines = Array.from(node.querySelectorAll(".cm-line, [class*='cm-line']"))
      .filter((line) => !line.querySelector(".cm-line, [class*='cm-line']"));
    if (codeMirrorLines.length) {
      return codeMirrorLines
        .map((line) => (line.textContent || "").replace(/\u00a0/g, " "))
        .join("\n")
        .replace(/\n{3,}/g, "\n\n")
        .trimEnd();
    }

    const rendered = node.innerText || "";
    const raw = node.textContent || "";
    const structural = structuralCodeText(node);
    const text = [rendered, raw, structural]
      .sort((a, b) => (b.split("\n").length - a.split("\n").length) || (b.length - a.length))[0] || "";
    return text
      .replace(/\u00a0/g, " ")
      .replace(/\r\n?/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trimEnd();
  }

  function normalizeGenericCodeBlocks(root) {
    root.querySelectorAll([
      "pre",
      "code",
      ".cm-content",
      "[class*='cm-content']",
      "[data-language] code",
      "[data-highlight-language] code",
      "[class*='code-block'] code",
      "[class*='codeblock'] code",
      "[class*='syntax-highlighter'] code",
      "[class*='overflow-y-auto'] code",
    ].join(",")).forEach((node) => {
      if (!node.isConnected && !root.contains(node)) return;
      const closestPre = node.closest("pre");
      if (closestPre && closestPre !== node) return;
      if (node.closest("[data-word-code-block='1']")) return;
      if (!isGenericCodeBlockElement(node)) return;

      const code = codeTextFromElement(node);
      if (!code || code.length < 2) return;

      const pre = document.createElement("pre");
      pre.setAttribute("data-word-code-block", "1");
      const codeNode = document.createElement("code");
      codeNode.textContent = code;
      pre.appendChild(codeNode);
      node.replaceWith(pre);
    });
  }

  function imageKindFromAlt(img) {
    const roleNode = img.closest && img.closest("[data-message-author-role]");
    const role = roleNode && roleNode.getAttribute("data-message-author-role");
    if (role === "user" || role === "assistant") return role;

    const turn = img.closest && img.closest(SELECTORS.turn);
    const heading = turn && turn.querySelector("h4, [role='heading']");
    const headingText = (heading && heading.textContent || "").replace(/\s+/g, " ").trim();
    if (/^(你说|You said)[:：]?$/i.test(headingText)) return "user";
    if (/^(ChatGPT 说|ChatGPT said)[:：]?$/i.test(headingText)) return "assistant";

    const alt = (img.getAttribute("alt") || img.getAttribute("aria-label") || img.closest("button")?.getAttribute("aria-label") || img.closest("a")?.getAttribute("aria-label") || "").trim();
    if (alt === "已上传的图片" || /uploaded image/i.test(alt)) return "user";
    if (alt === "已生成图片" || /generated image/i.test(alt)) return "assistant";
    if (/^打开(?:第\s*\d+\s*张（共\s*\d+\s*张）)?图片[:：].+\.(?:png|jpe?g|webp|gif|bmp|avif)$/i.test(alt)) return "user";
    return "";
  }

  function sanitizeClone(source, role, options) {
    const clone = source.cloneNode(true);

    removeReasoningArtifacts(clone);
    normalizeMath(clone);
    normalizeGenericCodeBlocks(clone);
    unwrapMediaButtons(clone);

    clone.querySelectorAll(SELECTORS.removeFromClone).forEach((node) => node.remove());
    unwrapNoisyContainers(clone);
    preserveImageSources(clone);
    clone.querySelectorAll("[class]").forEach((node) => keepOwnClassesOnly(node));
    clone.querySelectorAll("[style]").forEach((node) => node.removeAttribute("style"));
    cleanAttributes(clone);
    clone.querySelectorAll("[aria-hidden]").forEach((node) => node.removeAttribute("aria-hidden"));
    clone.querySelectorAll("[data-start], [data-end], [data-message-id], [data-message-author-role]").forEach((node) => {
      node.removeAttribute("data-start");
      node.removeAttribute("data-end");
      node.removeAttribute("data-message-id");
      node.removeAttribute("data-message-author-role");
    });
    removePageNoise(clone);
    compactForWord(clone);
    preserveMeaningfulNewlines(clone);
    removeImagesForOtherRole(clone, role);

    if (!shouldIncludeImages(role, options)) {
      clone.querySelectorAll("img").forEach((img) => {
        const placeholder = document.createElement("span");
        placeholder.className = "omitted-image";
        placeholder.textContent = "[图片已省略]";
        img.replaceWith(placeholder);
      });
    }

    clone.querySelectorAll("a[href]").forEach((link) => {
      const href = link.getAttribute("href");
      if (!href || href.startsWith("javascript:")) link.removeAttribute("href");
    });

    return clone;
  }

  function isReasoningArtifact(node) {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) return false;
    return !!(
      node.closest("[role='region'][aria-label*='推理'], [role='region'][aria-label*='reason'], [data-testid*='thinking'], [data-testid*='reasoning']") ||
      (node.matches && node.matches("[role='region'][aria-label*='推理'], [role='region'][aria-label*='reason'], [data-testid*='thinking'], [data-testid*='reasoning']"))
    );
  }

  function removeReasoningArtifacts(root) {
    if (!root || !root.querySelectorAll) return;
    if (root.matches && isReasoningArtifact(root)) {
      root.textContent = "";
      return;
    }
    root.querySelectorAll("[role='region'][aria-label*='推理'], [role='region'][aria-label*='reason'], [data-testid*='thinking'], [data-testid*='reasoning']").forEach((node) => node.remove());
  }

  function removeImagesForOtherRole(root, role) {
    root.querySelectorAll("img").forEach((img) => {
      const kind = imageKindFromAlt(img);
      if (kind && kind !== role) img.remove();
    });
  }

  function removePageNoise(root) {
    const noisePatterns = [
      /^Thought for\s+\d+/i,
      /^思考\s*\d+/,
      /^编辑$/,
      /^Edit$/,
      /^复制$/,
      /^Copy$/,
      /^分享$/,
      /^Share$/,
    ];

    root.querySelectorAll("div, span, p").forEach((node) => {
      if (isInsideCodeBlock(node)) return;
      if (node.querySelector("img, table, pre, code, ul, ol, blockquote")) return;
      const text = node.textContent.trim().replace(/\s+/g, " ");
      if (noisePatterns.some((pattern) => pattern.test(text))) node.remove();
    });
  }

  function compactForWord(root) {
    root.querySelectorAll("br + br").forEach((node) => {
      if (!isInsideCodeBlock(node)) node.remove();
    });

    Array.from(root.querySelectorAll("div, span")).reverse().forEach((node) => {
      if (isInsideCodeBlock(node)) return;
      if (!node.textContent.trim() && !node.querySelector("img, table, pre, code, ul, ol, blockquote")) {
        node.remove();
        return;
      }

      const tag = node.tagName.toLowerCase();
      const hasImportantBlock = node.querySelector("img, table, pre, code, ul, ol, blockquote, figure");
      const hasOnlyWrapperChild = node.childElementCount === 1 && !directText(node) && !hasImportantBlock;

      if (tag === "span" && node.childElementCount) {
        node.replaceWith(...Array.from(node.childNodes));
        return;
      }

      if (tag === "div" && hasOnlyWrapperChild) {
        node.replaceWith(...Array.from(node.childNodes));
      }
    });

    root.querySelectorAll("p, li, div").forEach((node) => {
      if (isInsideCodeBlock(node)) return;
      node.normalize();
      let hasPreviousContent = false;
      for (const child of Array.from(node.childNodes)) {
        if (child.nodeType === Node.TEXT_NODE) {
          child.nodeValue = child.nodeValue.replace(/[ \t]{2,}/g, " ");
          if (!hasPreviousContent) {
            child.nodeValue = child.nodeValue.replace(/^[\s☐☑☒□✓✔]+(?=\S)/, "");
          }
          if (child.nodeValue.trim()) hasPreviousContent = true;
        } else if (child.nodeType === Node.ELEMENT_NODE && child.textContent.trim()) {
          hasPreviousContent = true;
        }
      }
    });

    removeEmptyMarkers(root);
  }

  function preserveMeaningfulNewlines(root) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);

    for (const node of nodes) {
      if (!node.nodeValue || !node.nodeValue.includes("\n")) continue;
      const parent = node.parentElement;
      if (!parent || parent.closest("pre, code, table") || isInsideCodeBlock(parent)) continue;

      const lines = node.nodeValue
        .split(/\r?\n/)
        .map((line) => line.replace(/[ \t]+$/g, ""))
        .filter((line) => line.trim());
      if (lines.length < 2) continue;

      const fragment = document.createDocumentFragment();
      lines.forEach((line, index) => {
        if (index) fragment.append(document.createElement("br"));
        fragment.append(document.createTextNode(line));
      });
      node.replaceWith(fragment);
    }
  }

  function removeEmptyMarkers(root) {
    const markerOnly = /^[\s\u00a0\u2022\u25cf\u25e6\u25aa\u25ab\u2023\u2219\uf0b7•·‣◦▪▫●\-–—☐☑☒□✓✔]*$/;

    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const textNodes = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode);
    textNodes.forEach((node) => {
      if (node.parentElement && isInsideCodeBlock(node.parentElement)) return;
      if (markerOnly.test(node.nodeValue)) node.remove();
    });

    Array.from(root.querySelectorAll("li, p, div")).reverse().forEach((node) => {
      if (isInsideCodeBlock(node)) return;
      if (node.querySelector("img, table, pre, code, ul, ol, blockquote, .math-inline, .math-block")) return;
      if (markerOnly.test(node.textContent)) node.remove();
    });

    Array.from(root.querySelectorAll("ul, ol")).reverse().forEach((list) => {
      const usefulItems = Array.from(list.querySelectorAll("li")).filter((li) => {
        return li.textContent.trim() || li.querySelector("img, table, pre, code, blockquote");
      });
      if (!usefulItems.length) list.remove();
    });
  }

  function directText(node) {
    return Array.from(node.childNodes)
      .filter((child) => child.nodeType === Node.TEXT_NODE)
      .map((child) => child.nodeValue.trim())
      .join("");
  }

  function unwrapMediaButtons(root) {
    const controls = Array.from(root.querySelectorAll("button"));
    if (root.matches && root.matches("button")) controls.unshift(root);

    for (const control of controls) {
      const images = Array.from(control.querySelectorAll("img")).filter((img) => {
        const kind = imageKindFromAlt(img);
        const box = img.getBoundingClientRect ? img.getBoundingClientRect() : { width: 0, height: 0 };
        return kind || box.width >= 80 || box.height >= 80;
      });
      if (!images.length) continue;

      const wrapper = document.createElement("figure");
      wrapper.appendChild(bestDisplayImage(images).cloneNode(true));
      control.replaceWith(wrapper);
    }
  }

  function bestDisplayImage(images) {
    return images
      .slice()
      .sort((a, b) => {
        const aKind = imageKindFromAlt(a) ? 1 : 0;
        const bKind = imageKindFromAlt(b) ? 1 : 0;
        if (aKind !== bKind) return bKind - aKind;
        const aBox = a.getBoundingClientRect ? a.getBoundingClientRect() : { width: 0, height: 0 };
        const bBox = b.getBoundingClientRect ? b.getBoundingClientRect() : { width: 0, height: 0 };
        return (bBox.width * bBox.height) - (aBox.width * aBox.height);
      })[0];
  }

  function unwrapNoisyContainers(root) {
    const isMeaningful = (node) => {
      const tag = node.tagName ? node.tagName.toLowerCase() : "";
      return [
        "p", "pre", "code", "table", "thead", "tbody", "tr", "th", "td", "ul", "ol", "li",
        "blockquote", "img", "picture", "figure", "figcaption", "a", "h1", "h2", "h3", "h4",
        "h5", "h6", "br", "hr",
      ].includes(tag);
    };

    Array.from(root.querySelectorAll("div, span")).reverse().forEach((node) => {
      if (isInsideCodeBlock(node)) return;
      if (node.id || node.querySelector("img, table, pre, code, ul, ol, blockquote")) return;
      if (isMeaningful(node)) return;
      if (node.childElementCount === 1 && node.textContent.trim()) {
        node.replaceWith(...Array.from(node.childNodes));
      }
    });
  }

  function cleanAttributes(root) {
    root.querySelectorAll("*").forEach((node) => {
      for (const attr of Array.from(node.attributes)) {
        const name = attr.name.toLowerCase();
        if (["class", "href", "src", "alt", "colspan", "rowspan", "data-word-image-src", "data-word-formula"].includes(name)) continue;
        node.removeAttribute(attr.name);
      }
    });
  }

  function keepOwnClassesOnly(node) {
    const allowed = new Set(["math-inline", "math-block", "omitted-image", "image-note"]);
    const kept = Array.from(node.classList).filter((name) => allowed.has(name));
    if (kept.length) {
      node.setAttribute("class", kept.join(" "));
    } else {
      node.removeAttribute("class");
    }
  }

  function preserveImageSources(root) {
    root.querySelectorAll("img").forEach((img) => {
      const source = bestImageSource(img);
      if (source) img.setAttribute("data-word-image-src", source);
    });
  }

  function isLikelyConversationTurn(candidate, roleNode) {
    if (!candidate || candidate === document.body || candidate === document.documentElement) return false;
    if (candidate.matches && candidate.matches(SELECTORS.turn)) return true;

    const hasRole = candidate.contains(roleNode);
    const hasNearbyMedia = candidate.querySelector("img, picture, figure");
    const hasArticleLikeWidth = candidate.getBoundingClientRect && candidate.getBoundingClientRect().width > 280;
    return hasRole && hasNearbyMedia && hasArticleLikeWidth;
  }

  function findMessageRoot(roleNode) {
    const explicit = roleNode.closest(SELECTORS.turn);
    if (explicit) return explicit;

    let current = roleNode;
    for (let depth = 0; depth < 8 && current && current.parentElement; depth += 1) {
      current = current.parentElement;
      if (isLikelyConversationTurn(current, roleNode)) return current;
    }

    return roleNode;
  }

  function collectMessageRecords() {
    const apiRecords = collectMessageRecordsFromChatGptApiCache();
    if (apiRecords.length) return mergeVisibleDomImagesIntoApiRecords(apiRecords);

    const records = [];
    const seen = new Set();
    const roleNodes = Array.from(document.querySelectorAll(SELECTORS.message));

    for (const roleNode of roleNodes) {
      if (isReasoningArtifact(roleNode)) continue;
      const role = roleNode.getAttribute("data-message-author-role") || "";
      const root = findMessageRoot(roleNode);
      if (isReasoningArtifact(root)) continue;
      if (seen.has(root)) continue;

      seen.add(root);
      records.push({ role, root });
    }

    attachNamedImageRecords(records, seen);
    attachOrphanImages(records, seen);
    return records.sort((a, b) => topOf(a.root) - topOf(b.root));
  }

  function attachNamedImageRecords(records, seen) {
    const images = Array.from(document.querySelectorAll("img[alt='已生成图片'], img[alt='已上传的图片']"));
    const usedKeys = new Set();

    for (const img of images) {
      const role = imageKindFromAlt(img);
      if (!role) continue;

      // If the image already lives inside a collected conversation turn, do not
      // create an extra media-only record. Otherwise DOCX export can emit one
      // empty role heading, such as "用户说:", per image after the real message.
      if (records.some((record) => record.root && record.root.contains && record.root.contains(img))) continue;

      const key = imageKey(img);
      if (key && usedKeys.has(key)) continue;
      if (key) usedKeys.add(key);

      const root = mediaRecordRoot(img);
      if (!root || seen.has(root)) continue;
      seen.add(root);
      records.push({ role, root, mediaOnly: true });
    }
  }

  function mediaRecordRoot(img) {
    return img.closest("figure, picture") || img.closest("button") || img.parentElement || img;
  }

  function topOf(node) {
    const rect = node.getBoundingClientRect ? node.getBoundingClientRect() : { top: 0 };
    return rect.top + window.scrollY;
  }

  function isUiImage(img) {
    if (img.closest?.(`#${IMAGE_VIEWER_ID}`)) return true;
    const src = bestImageSource(img);
    const alt = imageAccessibleLabel(img).toLowerCase();
    const box = img.getBoundingClientRect ? img.getBoundingClientRect() : { width: 0, height: 0 };
    const kind = imageKindFromAlt(img);

    if (!src) return true;
    if (isProfileOrAccountImage(img)) return true;
    if (kind) return false;
    if (box.width < 80 || box.height < 80) return true;
    if (/avatar|icon|logo|profile|user|个人资料|个人帐户|账户|账号|头像/.test(alt)) return true;
    if (img.closest("nav, header, footer, aside, button, a[href^='/g/']")) return true;
    return false;
  }

  function attachOrphanImages(records, seen) {
    const usedRoots = new Set(records.map((record) => record.root));
    const usedImageKeys = new Set();
    const images = Array.from(document.querySelectorAll("main img, [role='main'] img, img[alt='已生成图片'], img[alt='已上传的图片'], img"))
      .filter((img) => !isUiImage(img))
      .filter((img) => !records.some((record) => record.root.contains(img)))
      .filter((img) => {
        const key = imageKey(img);
        if (!key) return true;
        if (usedImageKeys.has(key)) return false;
        usedImageKeys.add(key);
        return true;
      });

    for (const img of images) {
      let root = img.closest(SELECTORS.turn) || img.closest("figure") || img.parentElement;
      for (let depth = 0; depth < 5 && root && root.parentElement; depth += 1) {
        const box = root.getBoundingClientRect ? root.getBoundingClientRect() : { width: 0, height: 0 };
        if (box.width >= img.getBoundingClientRect().width && box.height >= img.getBoundingClientRect().height) break;
        root = root.parentElement;
      }

      if (!root || usedRoots.has(root) || seen.has(root)) continue;

      const imageTop = topOf(img);
      let nearestRole = imageKindFromAlt(img) || "assistant";
      let nearestDistance = Infinity;
      if (!imageKindFromAlt(img)) {
        for (const record of records) {
          const distance = Math.abs(imageTop - topOf(record.root));
          if (distance < nearestDistance) {
            nearestDistance = distance;
            nearestRole = record.role || "assistant";
          }
        }
      }

      usedRoots.add(root);
      seen.add(root);
      records.push({ role: nearestRole, root });
    }
  }

  function imageKey(img) {
    const src = bestImageSource(img);
    if (src) return src.replace(/&amp;/g, "&");
    const alt = img.getAttribute("alt") || "";
    const box = img.getBoundingClientRect ? img.getBoundingClientRect() : { width: 0, height: 0 };
    return `${alt}:${Math.round(box.width)}x${Math.round(box.height)}:${Math.round(topOf(img))}`;
  }

  function bestImageSource(img) {
    const candidates = [
      img.getAttribute("data-word-image-src"),
      img.currentSrc,
      img.getAttribute("src"),
      img.getAttribute("data-src"),
      img.getAttribute("data-original"),
      img.getAttribute("data-image-src"),
      img.getAttribute("data-nimg") && img.getAttribute("src"),
    ].filter(Boolean);

    const nearbyEstuary = findNearbyEstuaryUrl(img);
    if (nearbyEstuary) candidates.unshift(nearbyEstuary);

    const srcset = img.getAttribute("srcset");
    if (srcset) {
      const parsed = srcset
        .split(",")
        .map((item) => {
          const parts = item.trim().split(/\s+/);
          const url = parts[0];
          const width = Number((parts[1] || "").replace(/[^\d.]/g, "")) || 0;
          return { url, width };
        })
        .filter((item) => item.url)
        .sort((a, b) => b.width - a.width);
      if (parsed[0]) candidates.unshift(parsed[0].url);
    }

    const picture = img.closest("picture");
    if (picture) {
      picture.querySelectorAll("source[srcset]").forEach((source) => {
        const first = source.getAttribute("srcset").split(",")[0].trim().split(/\s+/)[0];
        if (first) candidates.push(first);
      });
    }

    return candidates.find((value) => value && !value.startsWith("data:image/svg")) || "";
  }

  function findNearbyEstuaryUrl(node) {
    const exact = (value) => {
      if (!value) return "";
      const text = String(value).replace(/&amp;/g, "&");
      return /\/backend-api\/estuary\/content\?/.test(text) ? text : "";
    };

    let current = node;
    for (let depth = 0; depth < 6 && current; depth += 1) {
      for (const attr of ["href", "src", "data-src", "data-original", "data-image-src", "data-word-image-src"]) {
        const found = exact(current.getAttribute && current.getAttribute(attr));
        if (found) return found;
      }

      const linked = current.querySelector && current.querySelector("[href*='/backend-api/estuary/content'], [src*='/backend-api/estuary/content']");
      if (linked) {
        return exact(linked.getAttribute("href")) || exact(linked.getAttribute("src"));
      }

      current = current.parentElement;
    }

    return "";
  }

  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  }

  function gmRequestBlob(url) {
    return new Promise((resolve, reject) => {
      GM_xmlhttpRequest({
        method: "GET",
        url,
        headers: { Accept: "image/png,image/jpeg,image/gif,image/*,*/*;q=0.8" },
        responseType: "blob",
        timeout: AUTO_FETCH_TIMEOUT_MS,
        onload: (response) => {
          if (response.status >= 200 && response.status < 300 && response.response) {
            resolve(response.response);
          } else {
            reject(new Error(`HTTP ${response.status}`));
          }
        },
        onerror: () => reject(new Error("GM_xmlhttpRequest failed")),
        ontimeout: () => reject(new Error("GM_xmlhttpRequest timeout")),
      });
    });
  }

  async function fetchWithTimeout(url, options = {}, timeoutMs = AUTO_FETCH_TIMEOUT_MS, runtime = {}) {
    assertAutoRunActive(runtime);
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), timeoutMs);
    const signals = [controller.signal, runtime.signal].filter(Boolean);
    const signal = signals.length === 1 ? signals[0] : anyAbortSignal(signals);
    try {
      return await fetch(url, { ...options, signal });
    } finally {
      window.clearTimeout(timer);
    }
  }

  function anyAbortSignal(signals) {
    if (typeof AbortSignal !== "undefined" && AbortSignal.any) return AbortSignal.any(signals);
    const controller = new AbortController();
    const abort = () => controller.abort();
    for (const signal of signals) {
      if (signal.aborted) {
        controller.abort();
        break;
      }
      signal.addEventListener("abort", abort, { once: true });
    }
    return controller.signal;
  }

  async function imageToDataUrl(src, runtime = {}) {
    if (!src) throw new Error("empty image src");
    assertAutoRunActive(runtime);
    if (src.startsWith("data:")) return normalizeImageDataUrlForWord(src, runtime);

    const absolute = new URL(src.replace(/&amp;/g, "&"), location.href).href;

    if (absolute.startsWith("blob:")) {
      const response = await fetchWithTimeout(absolute, {}, AUTO_FETCH_TIMEOUT_MS, runtime);
      return normalizeImageDataUrlForWord(await blobToDataUrl(await response.blob()), runtime);
    }

    try {
      const response = await fetchWithTimeout(absolute, {
        credentials: "include",
        cache: "force-cache",
        headers: { Accept: "image/png,image/jpeg,image/gif,image/*,*/*;q=0.8" },
      }, AUTO_FETCH_TIMEOUT_MS, runtime);
      if (!response.ok) throw new Error(`HTTP ${response.status}`);
      return normalizeImageDataUrlForWord(await blobToDataUrl(await response.blob()), runtime);
    } catch (error) {
      assertAutoRunActive(runtime);
      const blob = await gmRequestBlob(absolute);
      return normalizeImageDataUrlForWord(await blobToDataUrl(blob), runtime);
    }
  }


  function normalizeImageDataUrlForWord(dataUrl, runtime = {}) {
    const parsed = dataUrlToMimeAndBase64(dataUrl);
    if (!parsed || /image\/(png|jpeg|jpg|gif)/i.test(parsed.mime)) return Promise.resolve(dataUrl);

    return new Promise((resolve, reject) => {
      assertAutoRunActive(runtime);
      const img = new Image();
      const timer = window.setTimeout(() => {
        img.onload = null;
        img.onerror = null;
        reject(new Error(`convert ${parsed.mime} image timeout`));
      }, AUTO_IMAGE_LOAD_TIMEOUT_MS);
      const abort = () => {
        window.clearTimeout(timer);
        img.onload = null;
        img.onerror = null;
        reject(new Error("自动保存已取消。"));
      };
      if (runtime.signal) runtime.signal.addEventListener("abort", abort, { once: true });
      img.onload = () => {
        window.clearTimeout(timer);
        try {
          const canvas = document.createElement("canvas");
          canvas.width = img.naturalWidth || img.width;
          canvas.height = img.naturalHeight || img.height;
          const ctx = canvas.getContext("2d");
          ctx.drawImage(img, 0, 0);
          resolve(canvas.toDataURL("image/png"));
        } catch (error) {
          reject(error);
        }
      };
      img.onerror = () => {
        window.clearTimeout(timer);
        reject(new Error(`cannot convert ${parsed.mime} image`));
      };
      img.src = dataUrl;
    });
  }


  function dataUrlToMimeAndBase64(dataUrl) {
    const match = /^data:([^;,]+)(?:;[^,]*)?,(.*)$/s.exec(dataUrl);
    if (!match) return null;
    return {
      mime: match[1] || "application/octet-stream",
      base64: match[2].replace(/\s+/g, ""),
    };
  }

  function extensionForMime(mime) {
    if (mime.includes("png")) return "png";
    if (mime.includes("jpeg") || mime.includes("jpg")) return "jpg";
    if (mime.includes("gif")) return "gif";
    if (mime.includes("webp")) return "webp";
    return "bin";
  }

  function readUint16Be(bytes, offset) {
    return (bytes[offset] << 8) | bytes[offset + 1];
  }

  function readUint16Le(bytes, offset) {
    return bytes[offset] | (bytes[offset + 1] << 8);
  }

  function readUint32Be(bytes, offset) {
    return (bytes[offset] * 0x1000000) + ((bytes[offset + 1] << 16) | (bytes[offset + 2] << 8) | bytes[offset + 3]);
  }

  function imageDimensionsFromBytes(bytes) {
    if (!bytes || bytes.length < 10) return {};

    if (
      bytes.length >= 24 &&
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47
    ) {
      return { width: readUint32Be(bytes, 16), height: readUint32Be(bytes, 20) };
    }

    if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes.length >= 10) {
      return { width: readUint16Le(bytes, 6), height: readUint16Le(bytes, 8) };
    }

    if (bytes[0] === 0xff && bytes[1] === 0xd8) {
      let offset = 2;
      while (offset + 9 < bytes.length) {
        while (bytes[offset] === 0xff) offset += 1;
        const marker = bytes[offset];
        offset += 1;
        if (marker === 0xd8 || marker === 0xd9) continue;
        const length = readUint16Be(bytes, offset);
        if (!length || offset + length > bytes.length) break;
        if (
          (marker >= 0xc0 && marker <= 0xc3) ||
          (marker >= 0xc5 && marker <= 0xc7) ||
          (marker >= 0xc9 && marker <= 0xcb) ||
          (marker >= 0xcd && marker <= 0xcf)
        ) {
          return { height: readUint16Be(bytes, offset + 3), width: readUint16Be(bytes, offset + 5) };
        }
        offset += length;
      }
    }

    return {};
  }

  function appendImagePart(imageParts, dataUrl) {
    const parsed = dataUrlToMimeAndBase64(dataUrl);
    if (!parsed) throw new Error("unrecognized data URL");

    const index = imageParts.length + 1;
    const cid = `chatgpt-image-${index}`;
    const ext = extensionForMime(parsed.mime);
    const location = `images/image-${index}.${ext}`;
    const dimensions = imageDimensionsFromBytes(base64HeaderToBytes(parsed.base64));
    imageParts.push({
      cid,
      mime: parsed.mime,
      location,
      base64: parsed.base64,
      width: dimensions.width || 0,
      height: dimensions.height || 0,
    });
    return { cid, location };
  }

  async function embedImages(root, imageParts, role, options, seenImageKeys, runtime = {}) {
    if (!shouldIncludeImages(role, options)) return;

    const images = Array.from(root.querySelectorAll("img"));
    for (const img of images) {
      assertAutoRunActive(runtime);
      await yieldToBrowser();
      try {
        const key = imageKey(img);
        if (key && seenImageKeys.has(key)) {
          img.remove();
          continue;
        }
        if (key) seenImageKeys.add(key);


        const imageSource = bestImageSource(img);
        if (runtime.logger) runtime.logger.info("embedding image start", { alt: img.alt || "", srcPrefix: String(imageSource || "").slice(0, 120), memory: memorySummary() });
        const dataUrl = await imageToDataUrl(imageSource, runtime);
        assertAutoRunActive(runtime);
        const parsedImage = dataUrlToMimeAndBase64(dataUrl);
        if (runtime.logger) runtime.logger.info("embedding image fetched", { mime: parsedImage ? parsedImage.mime : "", estimatedBytes: parsedImage ? estimatedBase64Bytes(parsedImage.base64) : 0, memory: memorySummary() });
        const imagePart = appendImagePart(imageParts, dataUrl);
        runtime.embeddedImages = (runtime.embeddedImages || 0) + 1;
        imageParts[imageParts.length - 1].alt = img.alt || "";
        img.setAttribute("src", imagePart.location);
        img.setAttribute("height", "151");
        img.removeAttribute("srcset");
        img.removeAttribute("loading");
        img.removeAttribute("decoding");
        if (img.alt) {
          const note = document.createElement("div");
          note.className = "image-note";
          note.textContent = img.alt;
          img.after(note);
        }
      } catch (error) {
        if (runtime.logger) runtime.logger.warn("embedding image failed", { message: error.message, stack: error.stack, memory: memorySummary() });
        const placeholder = document.createElement("span");
        placeholder.className = "omitted-image";
        placeholder.textContent = `[图片无法嵌入: ${error.message}]`;
        img.replaceWith(placeholder);
      }
    }
  }


  function buildMhtml(html, imageParts) {
    const boundary = `----=_NextPart_${Date.now()}_${Math.random().toString(16).slice(2)}`;
    const lines = [
      "MIME-Version: 1.0",
      `Content-Type: multipart/related; boundary="${boundary}"`,
      "",
      `--${boundary}`,
      'Content-Type: text/html; charset="utf-8"',
      "Content-Transfer-Encoding: base64",
      "Content-Location: file:///chatgpt-conversation.htm",
      "",
      utf8ToWrappedBase64(html),
      "",
    ];

    for (const image of imageParts) {
      lines.push(
        `--${boundary}`,
        `Content-Type: ${image.mime}`,
        "Content-Transfer-Encoding: base64",
        `Content-ID: <${image.cid}>`,
        `Content-Location: ${image.location}`,
        "",
        wrapBase64(image.base64),
        "",
      );
    }

    lines.push(`--${boundary}--`, "");
    return lines.join("\r\n");
  }

  function utf8ToWrappedBase64(input) {
    const bytes = new TextEncoder().encode(input);
    let binary = "";
    const chunkSize = 0x8000;

    for (let index = 0; index < bytes.length; index += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(index, index + chunkSize));
    }
    return wrapBase64(btoa(binary));
  }

  function wrapBase64(value) {
    return value.replace(/(.{1,76})/g, "$1\r\n").trim();
  }

  function parseExtraImageUrls(value) {
    return String(value || "")
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter(Boolean);
  }

  function textFromNode(node) {
    return (node.textContent || "").replace(/\n{3,}/g, "\n\n").trim();
  }

  function nodeToMarkdown(node) {
    if (!node) return "";
    if (node.nodeType === Node.TEXT_NODE) return node.nodeValue || "";
    if (node.nodeType !== Node.ELEMENT_NODE) return "";

    const tag = node.tagName.toLowerCase();
    const children = () => Array.from(node.childNodes).map(nodeToMarkdown).join("");

    if (tag === "img") {
      const src = node.getAttribute("src") || "";
      if (!src) return "";
      const alt = node.getAttribute("alt") || "image";
      return `\n\n![${alt}](${src})\n\n`;
    }
    if (tag === "br") return "\n";
    if (tag === "pre") return `\n\n\`\`\`\n${codeTextFromElement(node)}\n\`\`\`\n\n`;
    if (tag === "code" && !node.closest("pre")) return `\`${textFromNode(node)}\``;
    if (/^h[1-6]$/.test(tag)) return `\n\n${"#".repeat(Number(tag[1]))} ${textFromNode(node)}\n\n`;
    if (tag === "li") return `- ${children().trim()}\n`;
    if (tag === "ul" || tag === "ol") return `\n${children()}\n`;
    if (tag === "table") return `\n\n${tableToMarkdown(node)}\n\n`;
    if (["p", "div", "section", "article", "blockquote"].includes(tag)) {
      const content = children().trim();
      return content ? `${content}\n\n` : "";
    }
    return children();
  }

  function directTableRows(tableNode) {
    if (!tableNode) return [];
    const directSections = Array.from(tableNode.children || []).filter((child) => /^(thead|tbody|tfoot)$/i.test(child.tagName || ""));
    const directRows = directSections.length
      ? directSections.flatMap((section) => Array.from(section.children || []))
      : Array.from(tableNode.children || []);
    const rows = directRows.filter((child) => /^tr$/i.test(child.tagName || ""));
    if (rows.length) return rows;
    return Array.from(tableNode.querySelectorAll("tr")).filter((tr) => tr.closest("table") === tableNode);
  }

  function safeTableColspan(value, remaining = DOCX_TABLE_MAX_COLUMNS) {
    const n = Number(value);
    const span = Number.isFinite(n) ? Math.floor(n) : 1;
    return Math.max(1, Math.min(DOCX_TABLE_MAX_COLUMNS, remaining, span || 1));
  }

  function limitTableCells(cells) {
    const limited = [];
    let used = 0;
    for (const cell of cells || []) {
      if (used >= DOCX_TABLE_MAX_COLUMNS) break;
      const remaining = DOCX_TABLE_MAX_COLUMNS - used;
      const span = safeTableColspan(cell.colspan, remaining);
      limited.push({ ...cell, colspan: span });
      used += span;
    }
    return limited;
  }

  function tableToMarkdown(tableNode) {
    const rows = directTableRows(tableNode)
      .map((tr) => Array.from(tr.children)
        .filter((cell) => /^(td|th)$/i.test(cell.tagName || ""))
        .map((cell) => (cell.innerText || cell.textContent || "").replace(/\s+/g, " ").trim())
        .slice(0, DOCX_TABLE_MAX_COLUMNS))
      .filter((row) => row.length && row.some((cell) => cell));
    if (!rows.length) return textFromNode(tableNode);
    const colCount = Math.min(DOCX_TABLE_MAX_COLUMNS, Math.max(1, ...rows.map((row) => row.length)));
    const padded = rows.map((row) => row.slice(0, colCount).concat(Array(Math.max(0, colCount - row.length)).fill("")));
    const escapeCell = (value) => String(value || "").replace(/\|/g, "\\|");
    const header = `| ${padded[0].map(escapeCell).join(" | ")} |`;
    const divider = `| ${Array.from({ length: colCount }, () => "---").join(" | ")} |`;
    const body = padded.slice(1).map((row) => `| ${row.map(escapeCell).join(" | ")} |`);
    return [header, divider, ...body].join("\n");
  }

  function htmlToMarkdownLight(root) {
    return nodeToMarkdown(root)
      .replace(/[ \t]+\n/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function normalizedBase64(base64) {
    return String(base64 || "").replace(/\s+/g, "");
  }

  function estimatedBase64Bytes(base64) {
    const clean = normalizedBase64(base64);
    if (!clean) return 0;
    let padding = 0;
    if (clean.endsWith("==")) padding = 2;
    else if (clean.endsWith("=")) padding = 1;
    return Math.max(0, Math.floor(clean.length * 3 / 4) - padding);
  }

  function base64ToBytes(base64) {
    const clean = normalizedBase64(base64);
    const estimated = estimatedBase64Bytes(clean);
    if (estimated > 0x7fffffff) throw new Error(`base64 payload too large: ${estimated} bytes`);
    const bytes = new Uint8Array(estimated);
    const chunkChars = 32768;
    let offset = 0;
    for (let start = 0; start < clean.length; start += chunkChars) {
      let end = Math.min(clean.length, start + chunkChars);
      if (end < clean.length) end -= (end - start) % 4;
      if (end <= start) end = Math.min(clean.length, start + 4);
      const binary = atob(clean.slice(start, end));
      for (let i = 0; i < binary.length; i += 1) bytes[offset + i] = binary.charCodeAt(i);
      offset += binary.length;
    }
    return offset === bytes.length ? bytes : bytes.slice(0, offset);
  }

  function base64HeaderToBytes(base64) {
    const clean = normalizedBase64(base64);
    let header = clean.slice(0, IMAGE_HEADER_BASE64_CHARS);
    header = header.slice(0, header.length - (header.length % 4));
    if (!header) return new Uint8Array(0);
    return base64ToBytes(header);
  }

  const TRANSPARENT_PNG_BASE64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=";


  const CRC32_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i += 1) {
      let c = i;
      for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[i] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) crc = CRC32_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  function dosDateTime(date) {
    const year = Math.max(1980, date.getFullYear());
    const time = (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2);
    const day = (year - 1980) << 9 | ((date.getMonth() + 1) << 5) | date.getDate();
    return { time, day };
  }

  function zipHeader(size) {
    const bytes = new Uint8Array(size);
    const view = new DataView(bytes.buffer);
    return { bytes, view };
  }

  function lazyBase64Data(base64, options = {}) {
    return { kind: "base64", base64, placeholderOnFailure: !!options.placeholderOnFailure };
  }

  function isLazyBase64Data(data) {
    return !!(data && typeof data === "object" && data.kind === "base64");
  }

  function estimateFileDataSize(data) {
    if (typeof data === "string") return new TextEncoder().encode(data).length;
    if (data instanceof Uint8Array) return data.length;
    if (data instanceof ArrayBuffer) return data.byteLength;
    if (ArrayBuffer.isView(data)) return data.byteLength;
    if (isLazyBase64Data(data)) return estimatedBase64Bytes(data.base64);
    return 0;
  }

  function fileDataToBytes(data, logger = null, name = "") {
    try {
      if (typeof data === "string") return new TextEncoder().encode(data);
      if (data instanceof Uint8Array) return data;
      if (data instanceof ArrayBuffer) return new Uint8Array(data);
      if (ArrayBuffer.isView(data)) return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
      if (isLazyBase64Data(data)) return base64ToBytes(data.base64);
    } catch (error) {
      if (isLazyBase64Data(data) && data.placeholderOnFailure) {
        if (logger) logger.warn(`image bytes failed; using 1x1 placeholder for ${name || "image"}`, { message: error.message, estimatedBytes: estimateFileDataSize(data) });
        return base64ToBytes(TRANSPARENT_PNG_BASE64);
      }
      throw error;
    }
    throw new Error(`unsupported zip data for ${name || "file"}`);
  }

  function zipCentralHeader(nameBytes, dataLength, crc, offset, now) {
    const centralHeader = zipHeader(46);
    centralHeader.view.setUint32(0, 0x02014b50, true);
    centralHeader.view.setUint16(4, 20, true);
    centralHeader.view.setUint16(6, 20, true);
    centralHeader.view.setUint16(8, 0x0800, true);
    centralHeader.view.setUint16(10, 0, true);
    centralHeader.view.setUint16(12, now.time, true);
    centralHeader.view.setUint16(14, now.day, true);
    centralHeader.view.setUint32(16, crc, true);
    centralHeader.view.setUint32(20, dataLength, true);
    centralHeader.view.setUint32(24, dataLength, true);
    centralHeader.view.setUint16(28, nameBytes.length, true);
    centralHeader.view.setUint16(30, 0, true);
    centralHeader.view.setUint16(32, 0, true);
    centralHeader.view.setUint16(34, 0, true);
    centralHeader.view.setUint16(36, 0, true);
    centralHeader.view.setUint32(38, 0, true);
    centralHeader.view.setUint32(42, offset, true);
    return centralHeader.bytes;
  }

  function zipLocalHeader(nameBytes, dataLength, crc, now) {
    const local = zipHeader(30);
    local.view.setUint32(0, 0x04034b50, true);
    local.view.setUint16(4, 20, true);
    local.view.setUint16(6, 0x0800, true);
    local.view.setUint16(8, 0, true);
    local.view.setUint16(10, now.time, true);
    local.view.setUint16(12, now.day, true);
    local.view.setUint32(14, crc, true);
    local.view.setUint32(18, dataLength, true);
    local.view.setUint32(22, dataLength, true);
    local.view.setUint16(26, nameBytes.length, true);
    local.view.setUint16(28, 0, true);
    return local.bytes;
  }

  async function writeZipFileToHandle(fileHandle, files, logger = null, runtime = {}) {
    const writable = await fileHandle.createWritable();
    try {
      await writeZipFilesToWritable(writable, files, logger, runtime);
      await writable.close();
    } catch (error) {
      try { await writable.abort(); } catch (_abortError) {}
      throw error;
    }
  }

  async function writeZipFilesToWritable(writable, files, logger = null, runtime = {}) {
    const encoder = new TextEncoder();
    const now = dosDateTime(new Date());
    const central = [];
    let offset = 0;
    let index = 0;
    for (const file of files) {
      assertAutoRunActive(runtime);
      index += 1;
      const safeName = file.name.replace(/\\/g, "/");
      const nameBytes = encoder.encode(safeName);
      const estimated = estimateFileDataSize(file.data);
      if (logger) logger.info(`zip stream ${index}/${files.length}: ${safeName}`, { estimatedBytes: estimated, offset, memory: memorySummary() });
      await yieldToBrowser();
      const data = fileDataToBytes(file.data, logger, safeName);
      const crc = crc32(data);
      const local = zipLocalHeader(nameBytes, data.length, crc, now);
      await writable.write(local);
      await writable.write(nameBytes);
      await writable.write(data);
      central.push(zipCentralHeader(nameBytes, data.length, crc, offset, now), nameBytes);
      offset += local.length + nameBytes.length + data.length;
      await yieldToBrowser();
    }

    const centralOffset = offset;
    const centralSize = central.reduce((sum, part) => sum + part.length, 0);
    for (const part of central) await writable.write(part);
    const end = zipHeader(22);
    end.view.setUint32(0, 0x06054b50, true);
    end.view.setUint16(8, files.length, true);
    end.view.setUint16(10, files.length, true);
    end.view.setUint32(12, centralSize, true);
    end.view.setUint32(16, centralOffset, true);
    end.view.setUint16(20, 0, true);
    await writable.write(end.bytes);
    if (logger) logger.info("zip stream finished", { files: files.length, centralSize, centralOffset, memory: memorySummary() });
  }

  function buildZipBlob(files) {
    const encoder = new TextEncoder();
    const now = dosDateTime(new Date());
    const parts = [];
    const central = [];
    let offset = 0;

    for (const file of files) {
      const nameBytes = encoder.encode(file.name.replace(/\\/g, "/"));
      const data = fileDataToBytes(file.data, null, file.name);
      const crc = crc32(data);

      const local = zipHeader(30);
      local.view.setUint32(0, 0x04034b50, true);
      local.view.setUint16(4, 20, true);
      local.view.setUint16(6, 0x0800, true);
      local.view.setUint16(8, 0, true);
      local.view.setUint16(10, now.time, true);
      local.view.setUint16(12, now.day, true);
      local.view.setUint32(14, crc, true);
      local.view.setUint32(18, data.length, true);
      local.view.setUint32(22, data.length, true);
      local.view.setUint16(26, nameBytes.length, true);
      local.view.setUint16(28, 0, true);
      parts.push(local.bytes, nameBytes, data);

      const centralHeader = zipHeader(46);
      centralHeader.view.setUint32(0, 0x02014b50, true);
      centralHeader.view.setUint16(4, 20, true);
      centralHeader.view.setUint16(6, 20, true);
      centralHeader.view.setUint16(8, 0x0800, true);
      centralHeader.view.setUint16(10, 0, true);
      centralHeader.view.setUint16(12, now.time, true);
      centralHeader.view.setUint16(14, now.day, true);
      centralHeader.view.setUint32(16, crc, true);
      centralHeader.view.setUint32(20, data.length, true);
      centralHeader.view.setUint32(24, data.length, true);
      centralHeader.view.setUint16(28, nameBytes.length, true);
      centralHeader.view.setUint16(30, 0, true);
      centralHeader.view.setUint16(32, 0, true);
      centralHeader.view.setUint16(34, 0, true);
      centralHeader.view.setUint16(36, 0, true);
      centralHeader.view.setUint32(38, 0, true);
      centralHeader.view.setUint32(42, offset, true);
      central.push(centralHeader.bytes, nameBytes);

      offset += local.bytes.length + nameBytes.length + data.length;
    }

    const centralOffset = offset;
    const centralSize = central.reduce((sum, part) => sum + part.length, 0);
    const end = zipHeader(22);
    end.view.setUint32(0, 0x06054b50, true);
    end.view.setUint16(8, files.length, true);
    end.view.setUint16(10, files.length, true);
    end.view.setUint32(12, centralSize, true);
    end.view.setUint32(16, centralOffset, true);
    end.view.setUint16(20, 0, true);

    return new Blob([...parts, ...central, end.bytes], { type: "application/zip" });
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function buildReadme(title, exportedAt, imageCount) {
    return `# ChatGPT 会话素材包说明

这是从 ChatGPT 页面导出的会话素材包，用于后续整理成 Word/PDF/报告。

## 文件结构

- \`conversation.md\`：会话正文，使用 Markdown 格式。
- \`conversation.html\`：会话正文的 HTML 版本，可用于预览排版。
- \`images/\`：会话中抓取到的图片文件，共 ${imageCount} 张。

## 图片说明

正文中的图片不是 base64，而是相对路径引用，例如：

\`\`\`markdown
![已生成图片](images/image-1.png)
\`\`\`

请保持 \`conversation.md\` 和 \`images/\` 文件夹的相对位置不变。

## 给豆包/整理助手的建议

请基于 \`conversation.md\` 整理为正式 Word 文档，并把 Markdown 中引用的本地图片插入到对应位置。不要把图片路径当作普通文本保留。

建议使用 Python 的 \`python-docx\` 生成 Word：

1. 读取 \`conversation.md\`。
2. 按行解析标题、段落、列表、代码块和图片语法。
3. 遇到 \`![alt](images/xxx)\` 时，用 \`python-docx\` 的 \`Document.add_picture(...)\` 插入图片。
4. 图片建议限制高度约 4cm 或宽度不超过页面正文宽度。
5. 保留“用户说 / GPT说”的会话层级，但可以根据报告需要重排、合并、润色。

## 元信息

- 标题：${title}
- 导出时间：${exportedAt}
- 来源：${location.href}
`;
  }

  function xmlEscape(value) {
    return String(value)
      .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function docxParagraphProperties(style, options = {}) {
    const props = [];
    if (style) props.push(`<w:pStyle w:val="${xmlEscape(style)}"/>`);
    if (options.align) props.push(`<w:jc w:val="${xmlEscape(options.align)}"/>`);
    if (options.keepNext) props.push("<w:keepNext/>");
    if (options.keepLines) props.push("<w:keepLines/>");
    return props.length ? `<w:pPr>${props.join("")}</w:pPr>` : "";
  }

  function docxRunProperties(options = {}) {
    const props = [];
    if (options.style) props.push(`<w:rStyle w:val="${xmlEscape(options.style)}"/>`);
    if (options.font) {
      const font = xmlEscape(options.font);
      props.push(`<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/>`);
    }
    if (options.bold) props.push("<w:b/><w:bCs/>");
    if (options.italic) props.push("<w:i/><w:iCs/>");
    if (options.color) props.push(`<w:color w:val="${xmlEscape(options.color)}"/>`);
    if (options.size) props.push(`<w:sz w:val="${xmlEscape(options.size)}"/><w:szCs w:val="${xmlEscape(options.size)}"/>`);
    if (options.verticalAlign) props.push(`<w:vertAlign w:val="${xmlEscape(options.verticalAlign)}"/>`);
    return props.length ? `<w:rPr>${props.join("")}</w:rPr>` : "";
  }

  function isEmojiCodePoint(cp) {
    return (
      cp === 0x00a9 || cp === 0x00ae || cp === 0x203c || cp === 0x2049 ||
      cp === 0x2122 || cp === 0x2139 ||
      (cp >= 0x2194 && cp <= 0x21aa) ||
      (cp >= 0x231a && cp <= 0x231b) ||
      cp === 0x2328 || cp === 0x23cf ||
      (cp >= 0x23e9 && cp <= 0x23f3) ||
      (cp >= 0x23f8 && cp <= 0x23fa) ||
      cp === 0x24c2 ||
      (cp >= 0x25aa && cp <= 0x25ab) ||
      cp === 0x25b6 || cp === 0x25c0 ||
      (cp >= 0x25fb && cp <= 0x25fe) ||
      (cp >= 0x2600 && cp <= 0x27bf) ||
      (cp >= 0x2934 && cp <= 0x2935) ||
      (cp >= 0x2b05 && cp <= 0x2b55) ||
      cp === 0x3030 || cp === 0x303d || cp === 0x3297 || cp === 0x3299 ||
      (cp >= 0x1f000 && cp <= 0x1faff)
    );
  }

  function isEmojiSequenceMark(cp) {
    return (
      cp === 0x200d ||
      cp === 0x20e3 ||
      cp === 0xfe0e ||
      cp === 0xfe0f ||
      (cp >= 0x1f3fb && cp <= 0x1f3ff)
    );
  }

  function isKeycapBase(ch, nextCp) {
    return !!nextCp && (nextCp === 0xfe0f || nextCp === 0x20e3) && /^[0-9#*]$/.test(ch);
  }

  function splitEmojiRuns(text) {
    const chars = Array.from(String(text || ""));
    const parts = [];
    let buffer = "";
    let bufferIsEmoji = false;

    const push = () => {
      if (buffer) parts.push({ text: buffer, emoji: bufferIsEmoji });
      buffer = "";
    };

    chars.forEach((ch, index) => {
      const cp = ch.codePointAt(0);
      const nextCp = chars[index + 1] ? chars[index + 1].codePointAt(0) : 0;
      const isEmoji = isEmojiCodePoint(cp) || isEmojiSequenceMark(cp) || isKeycapBase(ch, nextCp);
      if (buffer && isEmoji !== bufferIsEmoji) push();
      buffer += ch;
      bufferIsEmoji = isEmoji;
    });

    push();
    return parts;
  }

  function docxSingleTextRun(text, options = {}) {
    const runPr = docxRunProperties(options);
    return `<w:r>${runPr}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
  }

  function docxBreakRun(options = {}) {
    const runPr = docxRunProperties(options);
    return `<w:r>${runPr}<w:br/></w:r>`;
  }

  function docxTextRun(text, options = {}) {
    const runs = [];
    String(text || "").split(/\r?\n/).forEach((line, index) => {
      if (index) runs.push(docxBreakRun(options));
      const parts = splitEmojiRuns(line);
      if (!parts.length) {
        runs.push(docxSingleTextRun("", options));
        return;
      }
      parts.forEach((part) => {
        const runOptions = part.emoji ? { ...options, font: "Segoe UI Emoji" } : options;
        runs.push(docxSingleTextRun(part.text, runOptions));
      });
    });
    return runs.join("");
  }

  function mergeDocxRunOptions(base = {}, extra = {}) {
    return {
      ...base,
      ...extra,
      bold: !!base.bold || !!extra.bold,
      italic: !!base.italic || !!extra.italic,
    };
  }

  function docxRunsFromRichRuns(runs, baseOptions = {}) {
    return runs.map((run) => {
      if (run.omml) return `<m:oMath>${run.omml}</m:oMath>`;
      const options = mergeDocxRunOptions(baseOptions, run.options || {});
      return docxTextRun(run.text, options);
    }).join("");
  }

  function docxParagraph(text, style, options = {}) {
    return `<w:p>${docxParagraphProperties(style, options)}${docxTextRun(text, options.run)}</w:p>`;
  }

  function docxRichParagraph(runs, style, options = {}) {
    const visibleRuns = (runs || []).filter((run) => cleanDocxText(run.text));
    if (!visibleRuns.length) return "";
    return `<w:p>${docxParagraphProperties(style, options)}${docxRunsFromRichRuns(visibleRuns, options.run)}</w:p>`;
  }

  function decodeEscapedUnicode(value) {
    return String(value || "").replace(/\\u([0-9a-fA-F]{4})/g, (_match, hex) => {
      return String.fromCharCode(parseInt(hex, 16));
    });
  }

  function cleanFormulaSegment(value) {
    return cleanLatexForWord(decodeEscapedUnicode(value), { preserveLines: false });
  }

  function cleanFormulaPlainSegment(value) {
    const raw = decodeEscapedUnicode(value);
    const cleaned = cleanFormulaSegment(raw);
    if (!cleaned) return /^\s+$/.test(raw) ? " " : "";
    return `${/^\s/.test(raw) ? " " : ""}${cleaned}${/\s$/.test(raw) ? " " : ""}`;
  }

  const OMML_SYMBOLS = {
    alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", varepsilon: "ε",
    zeta: "ζ", eta: "η", theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ",
    lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", rho: "ρ", sigma: "σ",
    tau: "τ", upsilon: "υ", phi: "φ", varphi: "φ", chi: "χ", psi: "ψ", omega: "ω",
    Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π",
    Sigma: "Σ", Phi: "Φ", Psi: "Ψ", Omega: "Ω",
    pm: "±", times: "×", cdot: "·", le: "≤", leq: "≤", ge: "≥", geq: "≥",
    neq: "≠", ne: "≠", approx: "≈", sim: "∼", infty: "∞", to: "→", rightarrow: "→",
    leftarrow: "←", sum: "∑", prod: "∏", int: "∫", partial: "∂",
    hat: "^", cdots: "⋯", ldots: "…", dots: "…", vdots: "⋮", ddots: "⋱", quad: "  ",qquad: "    ",
  };


  const LATEX_TO_OMML_MAX_CHARS = 6000;
  const LATEX_TO_OMML_MAX_STEPS = 12000;
  const LATEX_TO_OMML_MAX_ATOMS = 4000;
  let activeLatexDebugContext = null;

  function latexDebugSnippet(value, limit = 260) {
    return String(value || "").replace(/\s+/g, " ").trim().slice(0, limit);
  }

  function warnLatexParserOnce(key, message, detail = {}) {
    const context = activeLatexDebugContext;
    if (!context || !context.logger || context[key]) return;
    context[key] = true;
    context.logger.warn(message, {
      ...detail,
      source: context.source || "formula",
      itemIndex: context.itemIndex || null,
      lineIndex: context.lineIndex || null,
      formulaChars: context.latex ? context.latex.length : 0,
      formulaSnippet: latexDebugSnippet(context.latex),
      memory: memorySummary(),
    });
  }

  function ommlRun(text) {
    if (!text) return "";
    return `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t xml:space="preserve">${xmlEscape(text)}</m:t></m:r>`;
  }

  function ommlGroup(content) {
    return content || ommlRun(" ");
  }

  function ommlArgumentSizePr(content) {
    // Conservative Word OMML guard: fractions already shrink their numerator/denominator;
    // when those arguments also contain subscripts/superscripts, Word can shrink them a
    // second time and make items like p_1 n_1 visually too small. Increase only those
    // fraction arguments by one OMML argument-size step instead of changing all formulas.
    return /<m:s(?:Sub|Sup|SubSup)>/.test(content || "")
      ? '<m:argPr><m:argSz m:val="1"/></m:argPr>'
      : "";
  }

  function ommlFraction(num, den) {
    const safeNum = ommlGroup(num);
    const safeDen = ommlGroup(den);
    return `<m:f><m:fPr><m:type m:val="bar"/></m:fPr><m:num>${ommlArgumentSizePr(safeNum)}${safeNum}</m:num><m:den>${ommlArgumentSizePr(safeDen)}${safeDen}</m:den></m:f>`;
  }

  function ommlScript(base, kind, script, secondScript = "") {
    if (kind === "subsup") {
      return `<m:sSubSup><m:e>${ommlGroup(base)}</m:e><m:sub>${ommlGroup(script)}</m:sub><m:sup>${ommlGroup(secondScript)}</m:sup></m:sSubSup>`;
    }
    if (kind === "sub") return `<m:sSub><m:e>${ommlGroup(base)}</m:e><m:sub>${ommlGroup(script)}</m:sub></m:sSub>`;
    return `<m:sSup><m:e>${ommlGroup(base)}</m:e><m:sup>${ommlGroup(script)}</m:sup></m:sSup>`;
  }

  function ommlAccent(content, mark = "̂") {
    return `<m:acc><m:accPr><m:chr m:val="${xmlEscape(mark)}"/></m:accPr><m:e>${ommlGroup(content)}</m:e></m:acc>`;
  }

  function ommlDelimiter(content, begin = "(", end = ")") {
    const endChr = end || ".";
    return `<m:d><m:dPr><m:begChr m:val="${xmlEscape(begin)}"/><m:endChr m:val="${xmlEscape(endChr)}"/></m:dPr><m:e>${ommlGroup(content)}</m:e></m:d>`;
  }

  function ommlBoxed(content) {
    return `<m:borderBox><m:borderBoxPr><m:hideTop m:val="0"/><m:hideBot m:val="0"/><m:hideLeft m:val="0"/><m:hideRight m:val="0"/></m:borderBoxPr><m:e>${ommlGroup(content)}</m:e></m:borderBox>`;
  }

  function ommlRadical(content) {
    return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${ommlGroup(content)}</m:e></m:rad>`;
  }

  function ommlEqArray(rows) {
    return `<m:eqArr>${rows.map((row) => `<m:e>${ommlGroup(row)}</m:e>`).join("")}</m:eqArr>`;
  }

  function stripFormulaDelimiters(value) {
    return String(value || "")
      .replace(/^\s*\\\[/, "").replace(/\\\]\s*$/, "")
      .replace(/^\s*\\\(/, "").replace(/\\\)\s*$/, "")
      .replace(/^\s*\$\$/, "").replace(/\$\$\s*$/, "")
      .replace(/^\s*\$/, "").replace(/\$\s*$/, "")
      .trim();
  }

  function latexGroupAt(input, index) {
    let i = index;
    while (/\s/.test(input[i] || "")) i += 1;
    if (input[i] !== "{") return { content: "", raw: "", end: i };
    let depth = 0;
    let start = i + 1;
    for (; i < input.length; i += 1) {
      const ch = input[i];
      if (ch === "\\" && i + 1 < input.length) {
        i += 1;
        continue;
      }
      if (ch === "{") depth += 1;
      if (ch === "}") {
        depth -= 1;
        if (depth === 0) return { content: input.slice(start, i), raw: input.slice(start - 1, i + 1), end: i + 1 };
      }
    }
    return { content: input.slice(start), raw: input.slice(start - 1), end: input.length };
  }

  function latexCommandAt(input, index) {
    let i = index + 1;
    let name = "";
    while (/[A-Za-z]/.test(input[i] || "")) {
      name += input[i];
      i += 1;
    }
    if (!name && i < input.length) {
      name = input[i];
      i += 1;
    }
    return { name, end: i };
  }

  function parseLatexToOmml(input, start = 0, stopChar = "") {
    input = String(input || "");
    const atoms = [];
    let i = start;
    let steps = 0;

    const parseScriptOperand = () => {
      while (/\s/.test(input[i] || "")) i += 1;
      if (input[i] === "{") {
        const group = latexGroupAt(input, i);
        i = group.end;
        return parseLatexToOmml(group.content).omml;
      }
      if (input[i] === "\\") {
        const before = i;
        const atom = parseOneAtom();
        if (i === before && i < input.length) {
          warnLatexParserOnce("warnedScriptStuck", "formula parser consumed a stuck script command", { index: i, char: input[i] });
          i += 1;
          return ommlRun(input[before] || " ");
        }
        return atom || ommlRun(" ");
      }
      if (i < input.length) {
        const ch = input[i];
        i += 1;
        return parseLatexToOmml(ch).omml || ommlRun(ch);
      }
      return ommlRun(" ");
    };

    const parseCommandArgument = () => {
      while (/\s/.test(input[i] || "")) i += 1;
      if (input[i] === "{") {
        const group = latexGroupAt(input, i);
        i = group.end;
        return parseLatexToOmml(group.content).omml;
      }
      if (input[i] === "\\") {
        const before = i;
        const atom = parseOneAtom();
        if (i === before && i < input.length) {
          warnLatexParserOnce("warnedCommandArgStuck", "formula parser consumed a stuck command argument", { index: i, char: input[i] });
          i += 1;
          return ommlRun(input[before] || " ");
        }
        return atom || ommlRun(" ");
      }
      const ch = input[i] || "";
      if (!ch || ch === "}" || (stopChar && ch === stopChar)) return ommlRun(" ");
      i += 1;
      return parseLatexToOmml(ch).omml || ommlRun(ch);
    };

    const parseOneAtom = () => {
      if (i >= input.length) return "";
      if (stopChar && input[i] === stopChar) return "";
      const ch = input[i];
      if (ch === "\\") {
        const command = latexCommandAt(input, i);
        i = command.end;
        const name = command.name;
        if (name === "boxed" || name === "fbox") {
          const group = latexGroupAt(input, i);
          i = group.end;
          return ommlBoxed(parseLatexToOmml(group.content).omml);
        }
        if (name === "frac" || name === "dfrac" || name === "tfrac") {
          // TeX allows single-token arguments such as \frac1{n_1}.
          // Older versions expected both arguments to be brace groups, so \frac1{n_1}
          // became a blank fraction followed by "1n_1" under radicals.
          const num = parseCommandArgument();
          const den = parseCommandArgument();
          return ommlFraction(num, den);
        }
        if (name === "sqrt") {
          const group = latexGroupAt(input, i);
          i = group.end;
          return ommlRadical(parseLatexToOmml(group.content).omml);
        }
        if (name === "hat" || name === "widehat") {
          const group = latexGroupAt(input, i);
          i = group.end;
          return ommlAccent(parseLatexToOmml(group.content).omml, "̂");
        }
        if (name === "bar" || name === "overline") {
          const group = latexGroupAt(input, i);
          i = group.end;
          return ommlAccent(parseLatexToOmml(group.content).omml, "̅");
        }
        if (name === "text" || name === "mathrm" || name === "operatorname") {
          const group = latexGroupAt(input, i);
          i = group.end;
          return ommlRun(group.content.replace(/\s+/g, " "));
        }
        if (name === "left" || name === "right") {
          const delimiter = input[i] || "";
          i += delimiter ? 1 : 0;
          return delimiter && delimiter !== "." ? ommlRun(delimiter) : "";
        }
        if (name === "begin") {
          const env = latexGroupAt(input, i);
          i = env.end;
          if (env.content === "cases" || env.content === "aligned" || env.content === "array") {
            const endToken = `\\end{${env.content}}`;
            const endIndex = input.indexOf(endToken, i);
            const body = endIndex >= 0 ? input.slice(i, endIndex) : input.slice(i);
            i = endIndex >= 0 ? endIndex + endToken.length : input.length;
            const rows = body
              .split(/\\\\/)
              .map((row) => row.trim())
              .filter(Boolean)
              .map((row) => row.split("&").map((part) => parseLatexToOmml(part.trim()).omml).join(ommlRun("  ")))
              .filter(Boolean);
            const arr = ommlEqArray(rows);
            return env.content === "cases" ? ommlDelimiter(arr, "{", ".") : arr;
          }
        }
        if (name in OMML_SYMBOLS) return ommlRun(OMML_SYMBOLS[name]);
        return ommlRun(name);
      }
      if (ch === "{") {
        const group = latexGroupAt(input, i);
        i = group.end;
        return parseLatexToOmml(group.content).omml;
      }
      if (ch === "(" || ch === "[" || ch === "|") {
        const endMap = { "(": ")", "[": "]", "|": "|" };
        const end = endMap[ch];
        const startDelimiter = ch;
        i += 1;
        const inner = parseLatexToOmml(input, i, end);
        i = inner.end + (input[inner.end] === end ? 1 : 0);
        return ommlDelimiter(inner.omml, startDelimiter, end);
      }
      let text = "";
      while (i < input.length) {
        const current = input[i];
        if ((stopChar && current === stopChar) || "\\{}_^()[]|".includes(current)) break;
        text += current;
        i += 1;
      }
      return ommlRun(text.replace(/\s+/g, " "));
    };

    while (i < input.length) {
      if (++steps > LATEX_TO_OMML_MAX_STEPS || atoms.length > LATEX_TO_OMML_MAX_ATOMS) {
        warnLatexParserOnce("warnedStepLimit", "formula parser hit the safety limit; falling back for the remaining part", { index: i, steps, atoms: atoms.length });
        atoms.push(ommlRun("…"));
        break;
      }
      if (stopChar && input[i] === stopChar) break;
      if (/\s/.test(input[i])) {
        i += 1;
        if (atoms.length && !atoms[atoms.length - 1].endsWith("> </m:t></m:r>")) atoms.push(ommlRun(" "));
        continue;
      }
      if (input[i] === "^" || input[i] === "_") {
        const firstOp = input[i];
        i += 1;
        const base = atoms.pop() || ommlRun(" ");
        const firstScript = parseScriptOperand();
        if ((firstOp === "_" && input[i] === "^") || (firstOp === "^" && input[i] === "_")) {
          const secondOp = input[i];
          i += 1;
          const secondScript = parseScriptOperand();
          atoms.push(firstOp === "_" && secondOp === "^"
            ? ommlScript(base, "subsup", firstScript, secondScript)
            : ommlScript(base, "subsup", secondScript, firstScript));
        } else {
          atoms.push(ommlScript(base, firstOp === "_" ? "sub" : "sup", firstScript));
        }
        continue;
      }
      const before = i;
      const atom = parseOneAtom();
      if (i === before) {
        const stuckChar = input[i] || "";
        warnLatexParserOnce("warnedParserStuck", "formula parser got stuck; consumed one character as plain text", { index: i, char: stuckChar });
        if (!stuckChar) break;
        atoms.push(ommlRun(stuckChar));
        i += 1;
      } else if (atom) {
        atoms.push(atom);
      }
    }
    return { omml: atoms.join(""), end: i };
  }

  function latexToOmml(value, context = {}) {
    const latex = stripFormulaDelimiters(decodeEscapedUnicode(value))
      .replace(/\\,/g, " ")
      .replace(/\\;/g, " ")
      .replace(/\\!/g, "")
      .trim();
    if (!latex) return "";
    const logger = context.logger || null;
    if (latex.length > LATEX_TO_OMML_MAX_CHARS) {
      if (logger) logger.warn("formula skipped because it is unusually long", {
        source: context.source || "formula",
        itemIndex: context.itemIndex || null,
        lineIndex: context.lineIndex || null,
        formulaChars: latex.length,
        formulaSnippet: latexDebugSnippet(latex),
        memory: memorySummary(),
      });
      return "";
    }
    const previousContext = activeLatexDebugContext;
    activeLatexDebugContext = { ...context, latex };
    try {
      return parseLatexToOmml(latex).omml;
    } catch (error) {
      if (logger) logger.warn("formula OMML conversion failed; using plain-text fallback", {
        source: context.source || "formula",
        itemIndex: context.itemIndex || null,
        lineIndex: context.lineIndex || null,
        name: error.name,
        message: error.message,
        stack: error.stack,
        formulaChars: latex.length,
        formulaSnippet: latexDebugSnippet(latex),
        memory: memorySummary(),
      });
      return "";
    } finally {
      activeLatexDebugContext = previousContext;
    }
  }

  function docxFormulaRuns(value) {
    const text = decodeEscapedUnicode(value)
      .replace(/\\begin\{(?:aligned|array|matrix|cases)\}/g, "")
      .replace(/\\end\{(?:aligned|array|matrix|cases)\}/g, "")
      .replace(/\\boxed\s*\{([^{}]*)\}/g, "$1")
      .replace(/\\operatorname\{([^{}]*)\}/g, "$1")
      .replace(/\\text\{([^{}]*)\}/g, "$1")
      .replace(/\\mathrm\{([^{}]*)\}/g, "$1")
      .replace(/\\left|\\right/g, "")
      .replace(/\\times/g, "×")
      .replace(/\\cdot/g, "·")
      .replace(/\\leq/g, "≤")
      .replace(/\\geq/g, "≥")
      .replace(/\\neq/g, "≠")
      .replace(/\\approx/g, "≈")
      .replace(/\\rightarrow/g, "→")
      .replace(/\\to/g, "→")
      .replace(/\\infty/g, "∞")
      .replace(/\\sum/g, "Σ")
      .replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, "($1)/($2)")
      .replace(/[{}]/g, "");

    const runs = [];
    const pattern = /([A-Za-z0-9]+)_([A-Za-z0-9\u4e00-\u9fff]+)|([A-Za-z0-9]+)_\{([^{}]+)\}/g;
    let cursor = 0;
    let match;
    while ((match = pattern.exec(text))) {
      if (match.index > cursor) {
        const plain = cleanFormulaPlainSegment(text.slice(cursor, match.index));
        if (plain) runs.push(docxTextRun(plain, { font: "Cambria Math" }));
      }

      const base = cleanFormulaSegment(match[1] || match[3]);
      const subscript = cleanFormulaSegment(match[2] || match[4]);
      if (base) runs.push(docxTextRun(base, { font: "Cambria Math" }));
      if (subscript) runs.push(docxTextRun(subscript, { font: "Cambria Math", size: "18", verticalAlign: "subscript" }));
      cursor = pattern.lastIndex;
    }

    if (cursor < text.length) {
      const rest = cleanFormulaPlainSegment(text.slice(cursor));
      if (rest) runs.push(docxTextRun(rest, { font: "Cambria Math" }));
    }

    if (!runs.length) {
      const fallback = cleanDocxFormulaText(value);
      if (fallback) runs.push(docxTextRun(fallback, { font: "Cambria Math" }));
    }
    return runs.join("");
  }

  function docxFormulaParagraph(text, context = {}) {
    const lines = String(text || "")
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter(Boolean);
    if (!lines.length) return "";

    const joinedLine = lines.join(" ")
      .replace(/\s+([,.;:!?])/g, "$1")
      .replace(/\(\s+/g, "(")
      .replace(/\s+\)/g, ")")
      .replace(/\[\s+/g, "[")
      .replace(/\s+\]/g, "]")
      .replace(/\{\s+/g, "{")
      .replace(/\s+\}/g, "}")
      .replace(/\s{2,}/g, " ")
      .trim();

    if (lines.length > 1 && joinedLine) {
      const ommlJoined = latexToOmml(joinedLine, { ...context, source: context.source || "formula paragraph", lineIndex: 0, multilineJoin: true });
      if (ommlJoined) {
        return `<w:p>${docxParagraphProperties("Formula", { align: "center" })}<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${ommlJoined}</m:oMath></m:oMathPara></w:p>`;
      }
    }

    return lines
      .map((line, lineIndex) => {
        const omml = latexToOmml(line, { ...context, source: context.source || "formula paragraph", lineIndex: lineIndex + 1 });
        if (omml) {
          return `<w:p>${docxParagraphProperties("Formula", { align: "center" })}<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${omml}</m:oMath></m:oMathPara></w:p>`;
        }
        return `<w:p>${docxParagraphProperties("Formula", { align: "center" })}${docxFormulaRuns(line)}</w:p>`;
      })
      .join("");
  }

  function cleanDocxText(value) {
    return String(value || "")
      .replace(/!\[[^\]]*\]\(data:image\/[^)]+\)/gi, "")
      .replace(/data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\r\n]+/gi, "")
      .replace(/\s{2,}/g, " ")
      .trim();
  }

  function cleanDocxRichText(value) {
    return String(value || "")
      .replace(/!\[[^\]]*\]\(data:image\/[^)]+\)/gi, "")
      .replace(/data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\r\n]+/gi, "")
      .replace(/[ \t\r\n]+/g, " ");
  }

  function cleanDocxCodeText(value) {
    return String(value || "")
      .replace(/!\[[^\]]*\]\(data:image\/[^)]+\)/gi, "")
      .replace(/data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\r\n]+/gi, "")
      .replace(/\r\n?/g, "\n")
      .replace(/[ \t]+\n/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function cleanDocxFormulaText(value) {
    return cleanLatexForWord(value, { preserveLines: true })
      .replace(/data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\r\n]+/gi, "")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  const DOCX_PAGE = {
    widthTwips: 11906,
    heightTwips: 16838,
    marginTwips: 1440,
    contentWidthTwips: 9026,
    maxImageCx: 5334000,
    maxImageCy: 6480000,
    fallbackImageCy: 3999900,
  };

  function docxCodeBlock(text) {
    const cleaned = cleanDocxCodeText(text);
    if (!cleaned) return "";
    return docxParagraph(cleaned, "CodeBlock");
  }

  function scaledDocxImageExtent(image) {
    const width = Number(image.width) || 0;
    const height = Number(image.height) || 0;
    if (!width || !height) {
      return { cx: DOCX_PAGE.maxImageCx, cy: DOCX_PAGE.fallbackImageCy };
    }

    let cx = DOCX_PAGE.maxImageCx;
    let cy = Math.round(cx * height / width);
    if (cy > DOCX_PAGE.maxImageCy) {
      cy = DOCX_PAGE.maxImageCy;
      cx = Math.round(cy * width / height);
    }
    return { cx: Math.max(360000, cx), cy: Math.max(360000, cy) };
  }

  function docxImageParagraph(relId, image, index) {
    const { cx, cy } = scaledDocxImageExtent(image);
    const docPrId = 1000 + index;
    const name = `Picture ${index + 1}`;
    const descr = image.alt || image.location || name;
    return `<w:p><w:pPr><w:pStyle w:val="CaptionedFigure"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="114300" distR="114300" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${docPrId}" name="${xmlEscape(name)}" descr="${xmlEscape(descr)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${xmlEscape(name)}" descr="${xmlEscape(descr)}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="${xmlEscape(relId)}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  }

  function contentTypeForExt(ext) {
    const normalized = ext.toLowerCase();
    if (normalized === "png") return "image/png";
    if (normalized === "jpg" || normalized === "jpeg") return "image/jpeg";
    if (normalized === "gif") return "image/gif";
    if (normalized === "webp") return "image/webp";
    return "application/octet-stream";
  }

  function buildDocxStylesXml() {
    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">',
      '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Microsoft YaHei" w:cs="Aptos"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="312" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>',
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="60" w:line="312" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Microsoft YaHei" w:cs="Aptos"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="120" w:after="120" w:line="312" w:lineRule="auto"/></w:pPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="BodyTextTight"><w:name w:val="Body Text Tight"/><w:basedOn w:val="BodyText"/><w:pPr><w:spacing w:before="60" w:after="60" w:line="312" w:lineRule="auto"/></w:pPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="BlockQuote"><w:name w:val="Block Quote"/><w:basedOn w:val="BodyText"/><w:pPr><w:spacing w:before="0" w:after="96" w:line="288" w:lineRule="auto"/><w:ind w:left="360"/><w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="CBD5E1"/></w:pBdr></w:pPr><w:rPr><w:color w:val="111827"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:keepNext/><w:spacing w:before="480" w:after="240"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="335B8A"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="480" w:after="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="4F81BD"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="4F81BD"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="MessageRole"><w:name w:val="Message Role"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="4F81BD"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="Formula"><w:name w:val="Formula"/><w:basedOn w:val="BodyText"/><w:pPr><w:jc w:val="center"/><w:keepLines/><w:spacing w:before="120" w:after="160" w:line="276" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="Cambria Math" w:cs="Cambria Math"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="TableCell"><w:name w:val="Table Cell"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="60" w:after="60"/><w:ind w:left="80" w:right="80"/></w:pPr><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Microsoft YaHei" w:cs="Aptos"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="CodeBlock"><w:name w:val="Source Code"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="160" w:after="160" w:line="260" w:lineRule="auto"/><w:ind w:left="180" w:right="180"/><w:shd w:val="clear" w:color="auto" w:fill="F7F9FC"/><w:pBdr><w:top w:val="single" w:sz="6" w:space="4" w:color="D6DEE8"/><w:left w:val="single" w:sz="6" w:space="4" w:color="D6DEE8"/><w:bottom w:val="single" w:sz="6" w:space="4" w:color="D6DEE8"/><w:right w:val="single" w:sz="6" w:space="4" w:color="D6DEE8"/></w:pBdr></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei" w:cs="Consolas"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="ImageCaption"><w:name w:val="Image Caption"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="120"/></w:pPr><w:rPr><w:color w:val="6B7280"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>',
      '<w:style w:type="paragraph" w:styleId="CaptionedFigure"><w:name w:val="Captioned Figure"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:keepLines/><w:spacing w:before="160" w:after="80"/></w:pPr></w:style>',
      '</w:styles>',
    ].join("");
  }

  function buildDocxSettingsXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><m:mathPr><m:mathFont m:val="Cambria Math"/><m:brkBin m:val="before"/><m:brkBinSub m:val="--"/><m:smallFrac m:val="0"/><m:dispDef/><m:lMargin m:val="0"/><m:rMargin m:val="0"/><m:defJc m:val="centerGroup"/><m:wrapRight m:val="1"/><m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/></m:mathPr></w:settings>';
  }

  function buildDocxFontTableXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:font w:name="Aptos"/><w:font w:name="Microsoft YaHei"/><w:font w:name="Cambria Math"/><w:font w:name="Consolas"/><w:font w:name="Segoe UI Emoji"/></w:fonts>';
  }


  function docxTableItemFromNode(tableNode) {
    const rows = directTableRows(tableNode)
      .map((tr) => limitTableCells(Array.from(tr.children)
        .filter((cell) => /^(td|th)$/i.test(cell.tagName || ""))
        .map((cell) => ({
          text: cleanDocxText((cell.innerText || cell.textContent || "").replace(/\s+/g, " ")),
          header: cell.tagName.toLowerCase() === "th",
          colspan: safeTableColspan(cell.getAttribute("colspan")),
        }))))
      .filter((row) => row.length && row.some((cell) => cell.text));
    return rows.length ? { type: "table", rows } : null;
  }

  function docxTableCell(cell, widthTwips, isHeaderRow) {
    const span = safeTableColspan(cell.colspan);
    const tcPr = [
      `<w:tcW w:w="${Math.max(900, Math.floor(widthTwips * span))}" w:type="dxa"/>`,
      span > 1 ? `<w:gridSpan w:val="${span}"/>` : "",
      `<w:vAlign w:val="top"/>`,
      isHeaderRow || cell.header ? `<w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/>` : "",
    ].join("");
    return `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p>${docxParagraphProperties("TableCell")}${docxTextRun(cell.text, { bold: !!(isHeaderRow || cell.header) })}</w:p></w:tc>`;
  }

  function docxTable(rows) {
    const normalizedRows = (rows || []).filter((row) => row && row.length);
    if (!normalizedRows.length) return "";
    const colCount = Math.min(DOCX_TABLE_MAX_COLUMNS, Math.max(1, ...normalizedRows.map((row) => row.reduce((sum, cell) => sum + safeTableColspan(cell.colspan), 0))));
    const colWidth = Math.max(500, Math.floor(DOCX_PAGE.contentWidthTwips / colCount));
    const grid = Array.from({ length: colCount }, () => `<w:gridCol w:w="${colWidth}"/>`).join("");
    const borders = `<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/><w:left w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/><w:right w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/><w:insideH w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/><w:insideV w:val="single" w:sz="6" w:space="0" w:color="D1D5DB"/></w:tblBorders>`;
    const body = normalizedRows.map((row, index) => `<w:tr>${row.map((cell) => docxTableCell(cell, colWidth, index === 0)).join("")}</w:tr>`).join("");
    return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>${borders}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
  }

  function buildDocxFiles(title, docItems, imageParts, logger = null) {
    const relationships = [
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
      '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
      '<Relationship Id="rIdFontTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>',
    ];
    const contentTypes = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
      '<Default Extension="xml" ContentType="application/xml"/>',
    ];

    const imageRelByLocation = new Map();
    const imageContentTypes = new Set();
    imageParts.forEach((image, index) => {
      const relId = `rIdImage${index + 1}`;
      const ext = image.location.split(".").pop() || "bin";
      const target = `media/${image.location.split("/").pop()}`;
      imageRelByLocation.set(image.location, relId);
      relationships.push(`<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`);
      if (!imageContentTypes.has(ext)) {
        imageContentTypes.add(ext);
        contentTypes.push(`<Default Extension="${xmlEscape(ext)}" ContentType="${xmlEscape(contentTypeForExt(ext))}"/>`);
      }
    });

    contentTypes.push('<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>');
    contentTypes.push('<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>');
    contentTypes.push('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
    contentTypes.push('<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>');
    contentTypes.push('</Types>');

    const body = [];
    body.push(docxParagraph(title, "Title"));
    for (const [index, item] of docItems.entries()) {
      if (item.type === "role") body.push(docxParagraph(cleanDocxText(item.text), "MessageRole"));
      if (item.type === "heading") body.push(docxParagraph(cleanDocxText(item.text), "Heading1"));
      if (item.type === "subheading") body.push(docxParagraph(cleanDocxText(item.text), "Heading2"));
      if (item.type === "richParagraph") {
        const style = item.style || "BodyText";
        const paragraph = docxRichParagraph(item.runs, style);
        if (paragraph) body.push(paragraph);
      }
      if (item.type === "paragraph") {
        const text = cleanDocxText(item.text);
        if (text) body.push(docxParagraph(text, "BodyText"));
      }
      if (item.type === "formula") {
        const text = cleanDocxFormulaText(item.text);
        if (text) {
          if (logger) logger.info("formula item conversion start", { itemIndex: index + 1, chars: String(item.text || "").length, snippet: latexDebugSnippet(item.text), memory: memorySummary() });
          body.push(docxFormulaParagraph(item.text, { logger, itemIndex: index + 1, source: "block formula" }));
        }
      }
      if (item.type === "code") {
        const text = cleanDocxCodeText(item.text);
        if (text) body.push(docxCodeBlock(text));
      }
      if (item.type === "table") {
        try {
          const tableXml = docxTable(item.rows);
          if (tableXml) body.push(tableXml);
        } catch (error) {
          console.warn("[ChatGPT Word Backup] table conversion failed", error, item);
          body.push(docxParagraph(`[表格转换失败，已跳过：${error.message}]`, "BodyText"));
        }
      }
      if (item.type === "caption") {
        const text = cleanDocxText(item.text);
        if (text) body.push(docxParagraph(text, "ImageCaption"));
      }
      if (item.type === "image") {
        const relId = imageRelByLocation.get(item.location);
        const image = imageParts.find((part) => part.location === item.location) || item;
        if (relId) body.push(docxImageParagraph(relId, image, index));
      }
    }
    body.push(`<w:sectPr><w:pgSz w:w="${DOCX_PAGE.widthTwips}" w:h="${DOCX_PAGE.heightTwips}"/><w:pgMar w:top="${DOCX_PAGE.marginTwips}" w:right="${DOCX_PAGE.marginTwips}" w:bottom="${DOCX_PAGE.marginTwips}" w:left="${DOCX_PAGE.marginTwips}" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="720" w:num="1"/></w:sectPr>`);

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body.join("")}</w:body></w:document>`;
    const stylesXml = buildDocxStylesXml();

    const files = [
      { name: "[Content_Types].xml", data: contentTypes.join("") },
      { name: "_rels/.rels", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
      { name: "word/document.xml", data: documentXml },
      { name: "word/styles.xml", data: stylesXml },
      { name: "word/settings.xml", data: buildDocxSettingsXml() },
      { name: "word/fontTable.xml", data: buildDocxFontTableXml() },
      { name: "word/_rels/document.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships.join("")}</Relationships>` },
    ];

    for (const image of imageParts) {
      files.push({ name: `word/media/${image.location.split("/").pop()}`, data: lazyBase64Data(image.base64, { placeholderOnFailure: true }) });
    }
    return files;
  }

  function isDocxBlockTag(tag) {
    return ["p", "div", "section", "article", "li", "blockquote", "table", "tr", "br"].includes(tag);
  }

  function appendDocxTextItem(docItems, type, text) {
    const cleaned = type === "code"
      ? cleanDocxCodeText(text)
      : type === "formula"
        ? String(text || "")
          .replace(/data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\r\n]+/gi, "")
          .replace(/\n{3,}/g, "\n\n")
          .trim()
        : cleanDocxText(String(text || "").replace(/\s+/g, " "));
    if (cleaned) docItems.push({ type, text: cleaned });
  }

  function cleanDocxRichRuns(runs) {
    const cleaned = [];
    for (const run of runs || []) {
      if (run.omml) {
        cleaned.push({ omml: run.omml, text: cleanDocxText(run.text || ""), options: { ...(run.options || {}) } });
        continue;
      }
      const text = cleanDocxRichText(run.text);
      if (!text) continue;
      const last = cleaned[cleaned.length - 1];
      const options = run.options || {};
      if (last && !last.omml && !!last.options.bold === !!options.bold && !!last.options.italic === !!options.italic) {
        last.text += text;
      } else {
        cleaned.push({ text, options: { ...options } });
      }
    }
    if (cleaned.length) {
      if (cleaned[0].text) cleaned[0].text = cleaned[0].text.replace(/^\s+/, "");
      if (cleaned[cleaned.length - 1].text) cleaned[cleaned.length - 1].text = cleaned[cleaned.length - 1].text.replace(/\s+$/, "");
    }
    return cleaned.filter((run) => run.omml || run.text);
  }

  function appendDocxRichItem(docItems, style, runs) {
    const cleaned = cleanDocxRichRuns(runs);
    if (cleaned.length) docItems.push({ type: "richParagraph", style, runs: cleaned });
  }

  function richRunsFromNode(node, options = {}) {
    if (!node) return [];
    if (node.nodeType === Node.TEXT_NODE) {
      return [{ text: node.nodeValue || "", options }];
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return [];

    const tag = node.tagName.toLowerCase();
    if (["script", "style", "noscript", "svg", "canvas", "button"].includes(tag)) return [];
    if (tag === "br") return [{ text: "\n", options }];
    if (tag === "img") return [];
    if (node.classList.contains("math-inline")) {
      const rawFormula = node.getAttribute("data-word-formula") || node.textContent || "";
      const omml = latexToOmml(rawFormula, { source: "inline formula" });
      if (omml) return [{ omml, text: cleanDocxFormulaText(rawFormula), options }];
      return [{ text: cleanDocxFormulaText(rawFormula), options: { ...options, font: "Cambria Math" } }];
    }
    if (node.classList.contains("math-block") || isGenericCodeBlockElement(node)) return [];

    const childOptions = mergeDocxRunOptions(options, {
      bold: tag === "strong" || tag === "b",
      italic: tag === "em" || tag === "i",
    });
    return Array.from(node.childNodes).flatMap((child) => richRunsFromNode(child, childOptions));
  }

  function docxParagraphStyleFromNode(node) {
    if (node.closest && node.closest("blockquote")) return "BlockQuote";
    const text = cleanDocxText(node.textContent || "");
    if (text.length <= 24) return "BodyTextTight";
    return "BodyText";
  }

  function appendDocxItemsFromClone(clone, docItems) {
    const walker = document.createTreeWalker(clone, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
    let buffer = "";
    const flush = () => {
      appendDocxTextItem(docItems, "paragraph", buffer);
      buffer = "";
    };

    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (node.nodeType === Node.TEXT_NODE) {
        if (node.parentElement && node.parentElement.closest("p, li, blockquote")) continue;
        buffer += node.nodeValue;
        continue;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) continue;
      const tag = node.tagName.toLowerCase();

      if (tag === "table") {
        flush();
        const tableItem = docxTableItemFromNode(node);
        if (tableItem) docItems.push(tableItem);
        node.textContent = "";
        continue;
      }

      if (tag === "p" || tag === "li") {
        flush();
        appendDocxRichItem(docItems, docxParagraphStyleFromNode(node), richRunsFromNode(node));
        node.textContent = "";
        continue;
      }

      if (tag === "blockquote") {
        flush();
        if (!node.querySelector("p, li")) {
          appendDocxRichItem(docItems, "BlockQuote", richRunsFromNode(node));
          node.textContent = "";
        }
        continue;
      }

      if (node.classList.contains("math-block")) {
        flush();
        appendDocxTextItem(docItems, "formula", node.getAttribute("data-word-formula") || node.textContent);
        node.textContent = "";
        continue;
      }

      if (node.classList.contains("image-note")) {
        flush();
        appendDocxTextItem(docItems, "caption", node.textContent);
        node.textContent = "";
        continue;
      }

      if (tag === "img") {
        flush();
        const location = node.getAttribute("src");
        if (location) docItems.push({ type: "image", location });
        continue;
      }

      if (isGenericCodeBlockElement(node)) {
        flush();
        appendDocxTextItem(docItems, "code", codeTextFromElement(node));
        node.textContent = "";
        continue;
      }

      if (/^h[1-6]$/.test(tag)) {
        flush();
        appendDocxTextItem(docItems, tag === "h1" ? "heading" : "subheading", textFromNode(node));
        node.textContent = "";
        continue;
      }

      if (isDocxBlockTag(tag)) flush();
    }

    flush();
  }

  async function buildDocxExportPayload(options, runtime = {}) {
    const logger = runtime.logger || null;
    await warmChatGptConversationPayload();
    const records = collectMessageRecords();
    if (!records.length) throw new Error("No ChatGPT messages found.");

    const title = getConversationTitle();
    const imageParts = [];
    const seenImageKeys = new Set();
    const docItems = [];
    if (logger) logger.info("DOCX payload start", { title, records: records.length, options, memory: memorySummary() });

    for (const [recordIndex, { role, root }] of records.entries()) {
      assertAutoRunActive(runtime);
      await yieldToBrowser();
      if (logger) logger.info(`record ${recordIndex + 1}/${records.length} start`, {
        role,
        textChars: (root.innerText || root.textContent || "").length,
        images: root.querySelectorAll ? root.querySelectorAll("img").length : 0,
        tables: root.querySelectorAll ? root.querySelectorAll("table").length : 0,
        formulas: root.querySelectorAll ? root.querySelectorAll(".katex, .math, [class*='math']").length : 0,
        memory: memorySummary(),
      });
      const clone = sanitizeClone(root, role, options);
      await embedImages(clone, imageParts, role, options, seenImageKeys, runtime);
      const recordItems = [];
      appendDocxItemsFromClone(clone, recordItems);
      if (recordItems.length) {
        docItems.push({ type: "role", text: `${roleLabel(role)}:` });
        docItems.push(...recordItems);
      }
      if (logger) logger.info(`record ${recordIndex + 1}/${records.length} done`, { docItems: docItems.length, recordItems: recordItems.length, imageParts: imageParts.length, memory: memorySummary() });
    }

    const extraUrls = parseExtraImageUrls(options.extraImageUrls);
    if (extraUrls.length) {
      docItems.push({ type: "role", text: "Extra images:" });
      for (const url of extraUrls) {
        try {
          assertAutoRunActive(runtime);
          await yieldToBrowser();
          const imagePart = appendImagePart(imageParts, await imageToDataUrl(url, runtime));
          imageParts[imageParts.length - 1].alt = "extra image";
          docItems.push({ type: "image", location: imagePart.location });
        } catch (error) {
          docItems.push({ type: "paragraph", text: `Extra image failed: ${url} (${error.message})` });
        }
      }
    }

    const files = buildDocxFiles(title, docItems, imageParts, logger);
    if (logger) logger.info("buildDocxFiles done", {
      files: files.length,
      estimatedBytes: files.reduce((sum, file) => sum + estimateFileDataSize(file.data), 0),
      imageFiles: imageParts.length,
      memory: memorySummary(),
    });
    const documentFile = files.find((file) => file.name === "word/document.xml");
    const documentXml = documentFile ? String(documentFile.data) : "";
    if (/data:image\//i.test(documentXml)) {
      throw new Error("DOCX document.xml still contains data:image.");
    }

    const summary = {
      messageCount: records.length,
      items: docItems.length,
      paragraphs: docItems.filter((item) => item.type === "paragraph" || item.type === "richParagraph").length,
      formulas: docItems.filter((item) => item.type === "formula").length,
      imageCount: imageParts.length,
      textChars: docItems.reduce((sum, item) => {
        if (item.runs) return sum + item.runs.reduce((runSum, run) => runSum + (run.text || "").length, 0);
        return sum + (item.text || "").length;
      }, 0),
      documentXmlChars: documentXml.length,
    };

    return { title, files, docItems, imageParts, summary };
  }

  async function exportConversationDocx(options) {
    const button = document.getElementById(BUTTON_ID);
    const oldText = button.textContent;
    const logger = createDebugLogger("manual-docx");
    let title = getConversationTitle();
    let logPath = "";

    try {
      button.disabled = true;
      button.textContent = "DOCX...";
      logger.info("manual DOCX export clicked", { build: SCRIPT_BUILD, url: location.href, memory: memorySummary() });

      const directoryHandle = await ensureAutoSaveDirectory(true);
      logger.info("auto-save directory ready");

      const payload = await buildDocxExportPayload(options, { logger });
      title = payload.title;
      logger.info("DOCX export payload ready", payload.summary);

      const targetFolder = await autoSaveTargetFolder(directoryHandle);
      const filename = `${fileNameSafe(payload.title)}-${conversationIdForFile()}-${debugFileTimestamp()}.debug.docx`;
      const fileHandle = await targetFolder.handle.getFileHandle(filename, { create: true });
      logger.info("writing DOCX by streaming zip", { filename: `${targetFolder.path}/${filename}`, files: payload.files.length, memory: memorySummary() });
      await writeZipFileToHandle(fileHandle, payload.files, logger, {});
      logger.info("DOCX streaming save completed", { filename: `${targetFolder.path}/${filename}`, memory: memorySummary() });

      logPath = await writeDebugLogToAutoFolder(logger, payload.title, "manual-docx");
      alert(`DOCX 已保存到自动保存文件夹：\n${targetFolder.path}/${filename}\n\n调试日志：\n${logPath}`);
    } catch (error) {
      logger.error("DOCX export failed", { name: error.name, message: error.message, stack: error.stack, memory: memorySummary() });
      try {
        logPath = await writeDebugLogToAutoFolder(logger, title, "manual-docx-error");
      } catch (logError) {
        console.error("[ChatGPT Word Backup] failed to write debug log", logError);
      }
      console.error(error);
      alert(`DOCX export failed: ${error.message}${logPath ? `\n\n调试日志已写入：\n${logPath}` : "\n\n调试日志写入失败或未授权自动保存文件夹。"}`);
    } finally {
      button.disabled = false;
      button.textContent = oldText;
    }
  }

  async function exportConversationZip(options) {
    const button = document.getElementById(BUTTON_ID);
    const panel = document.getElementById(PANEL_ID);
    const oldText = button.textContent;

    try {
      button.disabled = true;
      button.textContent = "Packing...";

      await warmChatGptConversationPayload();
      const records = collectMessageRecords();
      if (!records.length) {
        alert("No ChatGPT messages found.");
        return;
      }

      const title = getConversationTitle();
      const exportedAt = new Date().toLocaleString();
      const imageParts = [];
      const seenImageKeys = new Set();
      const htmlSections = [];
      const markdownParts = [
        `# ${title}`,
        "",
        `Source: ${location.href}`,
        `Exported: ${exportedAt}`,
        "",
      ];

      for (const { role, root } of records) {
        const clone = sanitizeClone(root, role, options);
        await embedImages(clone, imageParts, role, options, seenImageKeys);
        const content = cleanFormulaHtml(clone.innerHTML.trim());
        const markdown = htmlToMarkdownLight(clone);
        if (!content && !markdown) continue;

        const label = roleLabel(role);
        htmlSections.push(`
          <section class="message">
            <div class="role ${htmlEscape(role)}">${htmlEscape(label)}</div>
            <div class="content">${content}</div>
          </section>
        `);
        markdownParts.push(`## ${label}`, "", markdown, "");
      }

      const extraUrls = parseExtraImageUrls(options.extraImageUrls);
      if (extraUrls.length) {
        const extraHtml = [];
        const extraMarkdown = [];
        for (const url of extraUrls) {
          try {
            const imagePart = appendImagePart(imageParts, await imageToDataUrl(url));
            extraHtml.push(`<img src="${htmlEscape(imagePart.location)}" alt="extra image">`);
            extraMarkdown.push(`![extra image](${imagePart.location})`);
          } catch (error) {
            extraMarkdown.push(`Extra image failed: ${url} (${error.message})`);
          }
        }
        htmlSections.push(`<section class="message"><div class="role assistant">Extra images</div><div class="content">${extraHtml.join("\n")}</div></section>`);
        markdownParts.push("## Extra images", "", extraMarkdown.join("\n\n"), "");
      }

      const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>${htmlEscape(title)}</title>
  <style>${WORD_CSS}</style>
</head>
<body>
  <div class="WordSection1">
    <h1>${htmlEscape(title)}</h1>
    <div class="meta">Source: ${htmlEscape(location.href)}<br>Exported: ${htmlEscape(exportedAt)}</div>
    ${htmlSections.join("\n")}
  </div>
</body>
</html>`;

      const files = [
        { name: "README.md", data: buildReadme(title, exportedAt, imageParts.length) },
        { name: "conversation.md", data: markdownParts.join("\n").replace(/\n{3,}/g, "\n\n") },
        { name: "conversation.html", data: html },
      ];

      for (const image of imageParts) {
        files.push({ name: image.location, data: base64ToBytes(image.base64) });
      }

      downloadBlob(buildZipBlob(files), `${fileNameSafe(title)}.zip`);
      panel.hidden = true;
    } catch (error) {
      console.error(error);
      alert(`Export failed: ${error.message}`);
    } finally {
      button.disabled = false;
      button.textContent = oldText;
    }
  }

  async function exportConversation(options) {
    const button = document.getElementById(BUTTON_ID);
    const panel = document.getElementById(PANEL_ID);
    const oldText = button.textContent;

    try {
      button.disabled = true;
      button.textContent = "导出中...";

      await warmChatGptConversationPayload();
      const records = collectMessageRecords();
      if (!records.length) {
        alert("没有找到可导出的 ChatGPT 消息。请确认当前页面是会话页面，并等待消息加载完成。");
        return;
      }

      const title = getConversationTitle();
      const exportedAt = new Date().toLocaleString();
      const imageParts = [];
      const seenImageKeys = new Set();
      const sections = [];

      for (const { role, root } of records) {
        const clone = sanitizeClone(root, role, options);
        await embedImages(clone, imageParts, role, options, seenImageKeys);

        const content = cleanFormulaHtml(clone.innerHTML.trim());
        if (!content) continue;

        sections.push(`
          <section class="message">
            <div class="role ${htmlEscape(role)}">${htmlEscape(roleLabel(role))}</div>
            <div class="content">${content}</div>
          </section>
        `);
      }

      const extraUrls = parseExtraImageUrls(options.extraImageUrls);
      if (extraUrls.length) {
        const extraImages = [];
        for (const url of extraUrls) {
          try {
            const imagePart = appendImagePart(imageParts, await imageToDataUrl(url));
            extraImages.push(`<img src="${htmlEscape(imagePart.location)}" alt="额外图片">`);
          } catch (error) {
            extraImages.push(`<p class="omitted-image">额外图片无法嵌入：${htmlEscape(url)} (${htmlEscape(error.message)})</p>`);
          }
        }

        sections.push(`
          <section class="message">
            <div class="role assistant">额外图片</div>
            <div class="content">${extraImages.join("\n")}</div>
          </section>
        `);
      }

      const html = `
        <!DOCTYPE html>
        <html xmlns:o="urn:schemas-microsoft-com:office:office"
              xmlns:w="urn:schemas-microsoft-com:office:word"
              xmlns="http://www.w3.org/TR/REC-html40">
        <head>
          <meta charset="utf-8">
          <title>${htmlEscape(title)}</title>
          <style>${WORD_CSS}</style>
        </head>
        <body>
          <div class="WordSection1">
            <h1>${htmlEscape(title)}</h1>
            <div class="meta">来源：${htmlEscape(location.href)}<br>导出时间：${htmlEscape(exportedAt)}</div>
            ${sections.join("\n")}
          </div>
        </body>
        </html>
      `;

      const mhtml = buildMhtml(html, imageParts);
      const blob = new Blob([mhtml], { type: "application/msword;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${fileNameSafe(title)}.doc`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      panel.hidden = true;
    } catch (error) {
      console.error(error);
      alert(`导出失败：${error.message}`);
    } finally {
      button.disabled = false;
      button.textContent = oldText;
    }
  }

  function start() {
    if (!location.hostname.includes("chatgpt.com") && !location.hostname.includes("chat.openai.com")) return;
    if (!document.body) {
      window.addEventListener("DOMContentLoaded", start, { once: true });
      return;
    }
    createUi();
  }

  installChatGptConversationFetchCapture();
  warmChatGptConversationPayload();
  start();

  const observer = new MutationObserver(() => {
    if (!document.getElementById(BUTTON_ID)) createUi();
  });
  observer.observe(document.documentElement, { childList: true, subtree: true });
})();
