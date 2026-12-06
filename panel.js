import { readXlsx, readIdsFromXlsx } from './xlsx.js';

const $ = id => document.getElementById(id);
let dataset = null;
let mailIds = [];
let attachmentIds = [];
let attachmentFiles = [];
let gmailOpen = false;
let selectedId = null;
let selectedTabId = null;
let uploadedListIds = [];
let uploadedListName = '';
const labels = { 'Sno': 'S. No.', 'Resume URL': 'Resume URL' };
const normalize = value => String(value ?? '').trim().toLowerCase();
const idHeader = () => dataset?.headers?.find(header => normalize(header) === 'id') ||
  dataset?.headers?.find(header => /\bid$/i.test(header)) || 'ID';
const recordId = record => record?.[idHeader()] || '';

function setStatus(message, error = false) {
  $('status').textContent = message;
  $('status').classList.toggle('error', error);
}
function updateDatasetLabel() {
  $('dataset').textContent = dataset
    ? `${dataset.records.length.toLocaleString()} records loaded from ${dataset.fileName}`
    : 'No sheet loaded';
  $('clear').disabled = !dataset;
}
function clearResults() { $('results').replaceChildren(); }
function safeUrl(value) {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' ? url.href : null;
  } catch { return null; }
}
function createRecordCard(record) {
  const card = document.createElement('article');
  card.className = 'card';
  const heading = document.createElement('h2');
  heading.textContent = record['Full Name'] || recordId(record) || 'Student';
  const subtitle = document.createElement('p');
  subtitle.className = 'subtitle';
  subtitle.textContent = `ID: ${recordId(record) || '—'}`;
  const fields = document.createElement('dl');
  fields.className = 'fields';
  for (const header of dataset.headers) {
    if (!header) continue;
    const dt = document.createElement('dt');
    dt.textContent = /\bid$/i.test(header) ? 'ID' : labels[header] || header;
    const dd = document.createElement('dd');
    const value = record[header] || '—';
    const url = header.toLowerCase().includes('url') ? safeUrl(value) : null;
    if (url) {
      const link = document.createElement('a');
      link.href = url;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      link.textContent = 'Open resume';
      dd.append(link);
    } else dd.textContent = value;
    fields.append(dt, dd);
  }
  card.append(heading, subtitle, fields);
  return card;
}
function showRecord(record) {
  clearResults();
  $('results').append(createRecordCard(record));
}
function renderUploadedList() {
  $('list-status').classList.remove('error');
  $('list-results').replaceChildren();
  $('list-detail').replaceChildren();
  if (!uploadedListIds.length) {
    $('list-status').textContent = uploadedListName ? `No IDs found in ${uploadedListName}.` : '';
    return;
  }
  if (!dataset) {
    $('list-status').textContent = 'Upload the student master sheet to compare this list.';
    return;
  }
  const byId = new Map(dataset.records.map(record => [normalize(recordId(record)), record]));
  let matched = 0;
  const fragment = document.createDocumentFragment();
  for (const id of uploadedListIds) {
    const record = byId.get(normalize(id));
    const row = document.createElement(record ? 'button' : 'div');
    row.className = `list-item ${record ? 'matched' : 'unmatched'}`;
    if (record) { row.type = 'button'; matched++; }
    const idLabel = document.createElement('span');
    idLabel.className = 'id';
    idLabel.textContent = id;
    const name = document.createElement('span');
    name.className = 'name';
    name.textContent = record?.['Full Name'] || '';
    const tag = document.createElement('span');
    tag.className = 'tag';
    tag.textContent = record ? 'Matched' : 'No match';
    row.append(idLabel, name, tag);
    if (record) row.addEventListener('click', () => {
      $('list-detail').replaceChildren(createRecordCard(record));
      $('list-detail').scrollIntoView({behavior: 'smooth', block: 'nearest'});
    });
    fragment.append(row);
  }
  $('list-results').append(fragment);
  $('list-status').textContent = `${matched} of ${uploadedListIds.length} IDs matched ${dataset.fileName}. Click a highlighted row for full details.`;
}
function showMailMatches() {
  if ($('query').value.trim()) return;
  clearResults();
  if (!dataset) { setStatus('Upload the Excel sheet once to start automatic matching.'); return; }
  if (selectedId) {
    const selected = dataset.records.find(record => normalize(recordId(record)) === normalize(selectedId));
    if (selected) {
      showRecord(selected);
      setStatus('Selected from the highlighted ID in Gmail.');
      return;
    }
    selectedId = null;
  }
  if (!gmailOpen) { setStatus('Open a Gmail message to see matching students automatically.'); return; }
  const allIds = [...new Set([...mailIds, ...attachmentIds])];
  if (!allIds.length) {
    const loading = attachmentFiles.some(file => file.loading);
    const failed = attachmentFiles.some(file => file.error);
    setStatus(loading ? 'Scanning Excel attachment…' : failed ? 'Could not read an Excel attachment from Gmail.' : 'No IDs found in this message or its Excel attachments.', failed);
    return;
  }
  const byId = new Map(dataset.records.map(record => [normalize(recordId(record)), record]));
  const matches = allIds.map(id => byId.get(normalize(id))).filter(Boolean);
  const sources = [mailIds.length ? 'email' : '', attachmentFiles.length ? `${attachmentFiles.length} Excel attachment${attachmentFiles.length === 1 ? '' : 's'}` : ''].filter(Boolean).join(' and ');
  const note = attachmentFiles.some(file => file.error) ? ' Some Excel attachments could not be read.' :
    attachmentFiles.some(file => file.loading) ? ' Scanning Excel attachment…' : '';
  setStatus(`${matches.length} of ${allIds.length} ID${allIds.length === 1 ? '' : 's'} from ${sources} matched the sheet.${note}`, attachmentFiles.some(file => file.error));
  if (!matches.length) return;
  for (const record of matches) $('results').append(createRecordCard(record));
}
function showMatches(matches) {
  clearResults();
  if (!matches.length) {
    const empty = document.createElement('p');
    empty.className = 'empty';
    empty.textContent = 'No matching student found in the uploaded sheet.';
    $('results').append(empty);
    return;
  }
  if (matches.length === 1) { showRecord(matches[0]); return; }
  for (const record of matches.slice(0, 50)) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'result-button';
    const name = document.createElement('strong');
    name.textContent = record['Full Name'] || 'Student';
    const meta = document.createElement('span');
    meta.textContent = `${recordId(record) || 'No ID'} · ${record['Email'] || 'No email'}`;
    button.append(name, meta);
    button.addEventListener('click', () => showRecord(record));
    $('results').append(button);
  }
  if (matches.length > 50) setStatus(`${matches.length} matches. Showing the first 50; enter more text to narrow the list.`);
}
function search(query) {
  if (!dataset) { clearResults(); return; }
  const term = normalize(query);
  if (!term) { showMailMatches(); return; }
  const exact = dataset.records.filter(record => normalize(recordId(record)) === term ||
    ['Email', 'Registration Number'].some(key => normalize(record[key]) === term));
  const matches = exact.length ? exact : dataset.records.filter(record =>
    normalize(recordId(record)).includes(term) ||
    ['Email', 'Registration Number', 'Full Name'].some(key => normalize(record[key]).includes(term)));
  showMatches(matches);
  if (matches.length <= 50) setStatus(`${matches.length} manual match${matches.length === 1 ? '' : 'es'}. Clear search to return to the email.`);
}

async function scanActiveTab() {
  try {
    const [tab] = await chrome.tabs.query({active: true, currentWindow: true});
    if (selectedTabId && tab?.id !== selectedTabId) {
      selectedId = null;
      selectedTabId = null;
    }
    gmailOpen = Boolean(tab?.id && /^https:\/\/mail\.google\.com\//.test(tab.url || ''));
    if (!gmailOpen) { mailIds = []; attachmentIds = []; attachmentFiles = []; showMailMatches(); return; }
    let response;
    try {
      response = await chrome.tabs.sendMessage(tab.id, {type: 'GET_VISIBLE_IDS'});
    } catch {
      // A Gmail tab that was already open when the extension was installed needs injection once.
      await chrome.scripting.executeScript({target: {tabId: tab.id}, files: ['content.js']});
      response = await chrome.tabs.sendMessage(tab.id, {type: 'GET_VISIBLE_IDS'});
    }
    mailIds = Array.isArray(response?.ids) ? response.ids : [];
    attachmentIds = Array.isArray(response?.attachmentIds) ? response.attachmentIds : [];
    attachmentFiles = Array.isArray(response?.attachmentFiles) ? response.attachmentFiles : [];
    if (selectedId && ![...mailIds, ...attachmentIds].some(id => normalize(id) === normalize(selectedId))) {
      selectedId = null;
      selectedTabId = null;
    }
    showMailMatches();
  } catch {
    gmailOpen = false;
    mailIds = [];
    attachmentIds = [];
    attachmentFiles = [];
    showMailMatches();
  }
}

chrome.runtime.onMessage.addListener((message, sender) => {
  if (message?.type === 'SHOW_ATTACHMENT_MATCHES') {
    selectedId = null;
    selectedTabId = null;
    $('query').value = '';
    scanActiveTab();
    return;
  }
  if (message?.type === 'SHOW_ID' && message.selected) {
    selectedId = message.selected.id;
    selectedTabId = message.selected.tabId;
    $('query').value = '';
    showMailMatches();
    return;
  }
  if (message?.type === 'ATTACHMENT_IDS_IN_MAIL' && sender.tab?.id) {
    chrome.tabs.query({active: true, currentWindow: true}).then(([tab]) => {
      if (tab?.id !== sender.tab.id) return;
      gmailOpen = true;
      attachmentIds = Array.isArray(message.ids) ? message.ids : [];
      attachmentFiles = Array.isArray(message.files) ? message.files : [];
      showMailMatches();
    });
    return;
  }
  if (message?.type !== 'IDS_IN_MAIL' || !sender.tab?.id) return;
  chrome.tabs.query({active: true, currentWindow: true}).then(([tab]) => {
    if (tab?.id !== sender.tab.id) return;
    gmailOpen = true;
    mailIds = Array.isArray(message.ids) ? message.ids : [];
    if (selectedId && ![...mailIds, ...attachmentIds].some(id => normalize(id) === normalize(selectedId))) {
      selectedId = null;
      selectedTabId = null;
    }
    showMailMatches();
  });
});
chrome.storage.onChanged.addListener((changes, area) => {
  if (area !== 'session' || !changes.selectedId?.newValue) return;
  selectedId = changes.selectedId.newValue.id;
  selectedTabId = changes.selectedId.newValue.tabId;
  $('query').value = '';
  showMailMatches();
});
chrome.tabs.onActivated.addListener(scanActiveTab);
chrome.tabs.onUpdated.addListener((_tabId, changeInfo) => {
  if (changeInfo.status === 'complete') scanActiveTab();
});

$('file').addEventListener('change', async event => {
  const file = event.target.files?.[0];
  if (!file) return;
  setStatus('Reading Excel sheet…');
  try {
    if (!/\.xlsx$/i.test(file.name)) throw new Error('Choose an .xlsx Excel file.');
    const parsed = await readXlsx(file);
    if (!parsed.records.length) throw new Error('No student records were found.');
    const candidate = {...parsed, fileName: file.name, importedAt: new Date().toISOString()};
    await chrome.storage.local.set({dataset: candidate});
    dataset = candidate;
    updateDatasetLabel();
    renderUploadedList();
    $('query').value = '';
    showMailMatches();
  } catch (error) {
    setStatus(error.message || 'Could not import this Excel file.', true);
  } finally { event.target.value = ''; }
});
$('query').addEventListener('input', event => search(event.target.value));
$('list-file').addEventListener('change', async event => {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    if (!dataset) throw new Error('Upload the student master sheet first.');
    if (!/\.xlsx$/i.test(file.name)) throw new Error('Choose an .xlsx ID list.');
    $('list-status').textContent = `Reading ${file.name}…`;
    uploadedListIds = await readIdsFromXlsx(file);
    uploadedListName = file.name;
    renderUploadedList();
  } catch (error) {
    $('list-status').textContent = error.message || 'Could not scan the ID list.';
    $('list-status').classList.add('error');
  }
  finally { event.target.value = ''; }
});
$('clear').addEventListener('click', async () => {
  await chrome.storage.local.remove('dataset');
  dataset = null;
  $('query').value = '';
  clearResults();
  updateDatasetLabel();
  renderUploadedList();
  showMailMatches();
});

const stored = await chrome.storage.local.get('dataset');
dataset = stored.dataset || null;
const selection = await chrome.storage.session.get('selectedId');
selectedId = selection.selectedId?.id || null;
selectedTabId = selection.selectedId?.tabId || null;
updateDatasetLabel();
await scanActiveTab();
