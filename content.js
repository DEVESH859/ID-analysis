// Highlight matching IDs without replacing or moving the Gmail message.
if (!globalThis.__idLookupInstalled) {
  globalThis.__idLookupInstalled = true;
  const ID_PATTERN = /\b[A-Z0-9]{8}\b/gi;
  let recordIds = new Set();
  let timer = null;
  let lastPublished = null;
  let lastAttachmentPublished = null;
  const attachmentCache = new Map();

  function ensureStyle() {
    if (document.getElementById('id-lookup-style')) return;
    const style = document.createElement('style');
    style.id = 'id-lookup-style';
    style.textContent = `.id-lookup-match{background:#ffe08a!important;color:#17243a!important;border-radius:3px;box-shadow:0 0 0 2px #ffe08a;cursor:pointer;text-decoration:underline dotted;text-underline-offset:2px}.id-lookup-match:hover,.id-lookup-match:focus{background:#ffca4a!important;box-shadow:0 0 0 3px #ffca4a;outline:2px solid #1764d6;outline-offset:2px}.id-attachment-badge{display:inline-block!important;margin:4px 6px!important;padding:4px 8px!important;border:1px solid #b9cdee!important;border-radius:8px!important;background:#f5f9ff!important;color:#174ea6!important;font:600 12px Arial,sans-serif!important;cursor:pointer!important}.id-attachment-badge:disabled{opacity:.7;cursor:default!important}`;
    (document.head || document.documentElement).append(style);
  }
  function idsIn(body) {
    const ids = new Set();
    for (const match of (body.innerText || '').matchAll(ID_PATTERN)) {
      ids.add(match[0].toUpperCase());
      if (ids.size >= 500) break;
    }
    return [...ids];
  }
  function visibleBodies() {
    return [...document.querySelectorAll('.a3s')]
      .filter(element => element.getClientRects().length > 0);
  }
  function visibleIds() {
    const ids = new Set();
    for (const body of visibleBodies()) {
      for (const id of idsIn(body)) ids.add(id);
    }
    return [...ids];
  }
  function attachmentCandidates() {
    const found = new Map();
    for (const link of document.querySelectorAll('a[href*="attid="],a[data-url*="attid="]')) {
      if (!link.closest('.adn')?.getClientRects().length) continue;
      const raw = link.getAttribute('href') || link.getAttribute('data-url');
      let url;
      try { url = new URL(raw, location.href); } catch { continue; }
      if (url.origin !== location.origin || !url.searchParams.has('attid')) continue;
      url.searchParams.set('view', 'att');
      url.searchParams.set('disp', 'attd');
      url.hash = '';
      const labels = [link.download, link.getAttribute('aria-label'), link.getAttribute('title'), link.textContent];
      let parent = link.parentElement;
      for (let i = 0; i < 4 && parent && !parent.classList.contains('adn'); i++, parent = parent.parentElement) {
        labels.push(parent.getAttribute('aria-label'), parent.getAttribute('data-tooltip'));
        if ((parent.innerText || '').length < 300) labels.push(parent.innerText);
      }
      const name = labels.filter(Boolean).join(' ').match(/[^\s<>:"|?*]+\.xlsx\b/i)?.[0];
      if (name && !found.has(url.href)) found.set(url.href, {url: url.href, name, link});
    }
    return [...found.values()];
  }
  function attachmentIds(candidates) {
    const ids = new Set();
    for (const candidate of candidates) {
      for (const id of attachmentCache.get(candidate.url)?.ids || []) ids.add(id);
    }
    return [...ids];
  }
  function publishAttachmentState(candidates) {
    const ids = attachmentIds(candidates);
    const signature = candidates.map(item => `${item.url}:${attachmentCache.get(item.url)?.loading || false}:${attachmentCache.get(item.url)?.error || ''}`).join('|') + ':' + ids.join('|');
    if (signature === lastAttachmentPublished) return;
    lastAttachmentPublished = signature;
    chrome.runtime.sendMessage({
      type: 'ATTACHMENT_IDS_IN_MAIL',
      ids,
      files: candidates.map(candidate => ({name: candidate.name, count: attachmentCache.get(candidate.url)?.ids?.length || 0,
        loading: Boolean(attachmentCache.get(candidate.url)?.loading), error: attachmentCache.get(candidate.url)?.error || ''}))
    }).catch(() => {});
  }
  function renderAttachmentBadges(candidates) {
    if (!recordIds.size) return;
    ensureStyle();
    for (const candidate of candidates) {
      const state = attachmentCache.get(candidate.url);
      let badge = candidate.link.nextElementSibling;
      if (!badge?.classList.contains('id-attachment-badge')) {
        badge = document.createElement('button');
        badge.type = 'button';
        badge.className = 'id-attachment-badge';
        candidate.link.insertAdjacentElement('afterend', badge);
      }
      const count = (state?.ids || []).filter(id => recordIds.has(id)).length;
      const label = state?.loading ? 'Scanning IDs…' : state?.error ? 'ID scan unavailable' :
        `${count} matching ID${count === 1 ? '' : 's'} · View`;
      if (badge.textContent !== label) badge.textContent = label;
      badge.disabled = Boolean(state?.loading || state?.error || !count);
      badge.onclick = event => {
        event.preventDefault();
        event.stopPropagation();
        chrome.runtime.sendMessage({type: 'OPEN_ATTACHMENT_MATCHES'}).catch(() => {});
      };
    }
  }
  async function scanAttachment(candidate) {
    attachmentCache.set(candidate.url, {loading: true});
    try {
      const response = await fetch(candidate.url, {credentials: 'include'});
      if (!response.ok) throw new Error(`Gmail returned ${response.status}`);
      const length = Number(response.headers.get('content-length') || 0);
      if (length > 15 * 1024 * 1024) throw new Error('Attachment is too large');
      const blob = await response.blob();
      if (blob.size > 15 * 1024 * 1024) throw new Error('Attachment is too large');
      const {readIdsFromXlsx} = await import(chrome.runtime.getURL('xlsx.js'));
      const ids = await readIdsFromXlsx(new File([blob], candidate.name));
      attachmentCache.set(candidate.url, {ids});
    } catch (error) {
      attachmentCache.set(candidate.url, {ids: [], error: String(error.message || error)});
    }
    const current = attachmentCandidates();
    renderAttachmentBadges(current);
    publishAttachmentState(current);
  }
  function openPerson(id) {
    chrome.runtime.sendMessage({type: 'OPEN_ID', id}).catch(() => {});
  }
  function makeHighlight(value) {
    const span = document.createElement('span');
    span.className = 'id-lookup-match';
    span.dataset.lookupId = value.toUpperCase();
    span.tabIndex = 0;
    span.setAttribute('role', 'button');
    span.title = 'Show student details in the ID sidebar';
    span.textContent = value;
    span.addEventListener('click', event => {
      event.preventDefault();
      event.stopPropagation();
      openPerson(span.dataset.lookupId);
    });
    span.addEventListener('keydown', event => {
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        openPerson(span.dataset.lookupId);
      }
    });
    return span;
  }
  function highlight(body) {
    const ids = idsIn(body).filter(id => recordIds.has(id));
    const existing = [...body.querySelectorAll('.id-lookup-match')];
    const signature = ids.join('|');
    const hasUnwrappedMatch = () => {
      const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        const parent = node.parentElement;
        if (!parent || parent.closest('a,script,style,textarea,input,[contenteditable="true"],.id-lookup-match')) continue;
        if ([...node.textContent.matchAll(ID_PATTERN)].some(match => recordIds.has(match[0].toUpperCase()))) return true;
      }
      return false;
    };
    if (body.__idHighlightSignature === signature && !hasUnwrappedMatch()) return;
    for (const span of existing) {
      const parent = span.parentNode;
      span.replaceWith(document.createTextNode(span.textContent));
      parent?.normalize();
    }
    body.__idHighlightSignature = signature;
    if (!ids.length) return;
    ensureStyle();
    const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
    const textNodes = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode);
    for (const node of textNodes) {
      const parent = node.parentElement;
      if (!parent || parent.closest('a,script,style,textarea,input,[contenteditable="true"]')) continue;
      const source = node.textContent;
      const matches = [...source.matchAll(ID_PATTERN)].filter(match => recordIds.has(match[0].toUpperCase()));
      if (!matches.length) continue;
      const fragment = document.createDocumentFragment();
      let position = 0;
      for (const match of matches) {
        if (match.index > position) fragment.append(document.createTextNode(source.slice(position, match.index)));
        fragment.append(makeHighlight(match[0]));
        position = match.index + match[0].length;
      }
      if (position < source.length) fragment.append(document.createTextNode(source.slice(position)));
      node.replaceWith(fragment);
    }
  }
  function scan() {
    const ids = new Set();
    for (const body of visibleBodies()) {
      for (const id of idsIn(body)) ids.add(id);
      highlight(body);
    }
    const signature = [...ids].join('|');
    if (signature !== lastPublished) {
      lastPublished = signature;
      chrome.runtime.sendMessage({type: 'IDS_IN_MAIL', ids: [...ids]}).catch(() => {});
    }
    const candidates = attachmentCandidates();
    if (recordIds.size) {
      for (const candidate of candidates) {
        if (!attachmentCache.has(candidate.url)) scanAttachment(candidate);
      }
    }
    renderAttachmentBadges(candidates);
    publishAttachmentState(candidates);
  }
  function schedule() {
    clearTimeout(timer);
    timer = setTimeout(scan, 250);
  }
  function useDataset(dataset) {
    const header = dataset?.headers?.find(value => String(value).trim().toLowerCase() === 'id') ||
      dataset?.headers?.find(value => /\bid$/i.test(String(value))) || 'ID';
    recordIds = new Set((dataset?.records || []).map(record => String(record[header] || '').trim().toUpperCase()));
    for (const body of visibleBodies()) body.__idHighlightSignature = null;
    schedule();
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.type === 'GET_VISIBLE_IDS') {
      const candidates = attachmentCandidates();
      sendResponse({ids: visibleIds(), attachmentIds: attachmentIds(candidates),
        attachmentFiles: candidates.map(candidate => ({name: candidate.name, count: attachmentCache.get(candidate.url)?.ids?.length || 0,
          loading: Boolean(attachmentCache.get(candidate.url)?.loading), error: attachmentCache.get(candidate.url)?.error || ''}))});
    }
  });
  new MutationObserver(schedule).observe(document.documentElement, {
    childList: true, subtree: true, characterData: true
  });
  chrome.storage.local.get('dataset').then(result => useDataset(result.dataset));
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === 'local' && changes.dataset) useDataset(changes.dataset.newValue);
  });
  schedule();
}
