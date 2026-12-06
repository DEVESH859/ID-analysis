chrome.runtime.onInstalled.addListener(() => {
  chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true });
});
chrome.runtime.onStartup.addListener(() => {
  chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true });
});

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type === 'OPEN_ATTACHMENT_MATCHES' && sender.tab?.id) {
    const opening = chrome.sidePanel.open({tabId: sender.tab.id});
    const clearing = chrome.storage.session.remove('selectedId');
    Promise.allSettled([opening, clearing]).then(results => {
      chrome.runtime.sendMessage({type: 'SHOW_ATTACHMENT_MATCHES'}).catch(() => {});
      sendResponse({ok: results[0].status === 'fulfilled'});
    });
    return true;
  }
  if (message?.type !== 'OPEN_ID' || !sender.tab?.id || !/^[A-Z0-9]{8}$/.test(message.id || '')) return;
  const selected = {id: message.id, tabId: sender.tab.id};
  // Start opening in the click's user-gesture context. Do not await storage first.
  const opening = chrome.sidePanel.open({tabId: sender.tab.id});
  const saving = chrome.storage.session.set({selectedId: selected});
  Promise.allSettled([opening, saving]).then(results => {
    chrome.runtime.sendMessage({type: 'SHOW_ID', selected}).catch(() => {});
    sendResponse({ok: results[0].status === 'fulfilled'});
  });
  return true;
});
