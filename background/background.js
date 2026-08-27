/**
 * MeetTranscript Pro — Background Service Worker (MV3)
 * Handles transcript persistence per tab and export messaging.
 */

const KEY = (tabId) => `transcript_${tabId}`;

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  const tabId = sender.tab?.id;
  if (!msg || !msg.type) return;

  if (msg.type === "MTP_SAVE" && tabId != null) {
    chrome.storage.local.set({ [KEY(tabId)]: msg.transcript || [] }, () => {
      const error = chrome.runtime.lastError?.message || "";
      sendResponse({ ok: !error, error });
    });
    return true;
  }

  if (msg.type === "MTP_GET") {
    const id = msg.tabId ?? tabId;
    chrome.storage.local.get(KEY(id), (data) => {
      sendResponse(data[KEY(id)] || []);
    });
    return true;
  }

  if (msg.type === "MTP_CLEAR" && msg.tabId != null) {
    chrome.storage.local.remove(KEY(msg.tabId));
  }
});

chrome.tabs.onRemoved.addListener((tabId) => {
  chrome.storage.local.remove(KEY(tabId));
});
