document.getElementById("open-meet").addEventListener("click", () => {
  chrome.tabs.create({ url: "https://meet.google.com/" });
});
document.getElementById("open-teams").addEventListener("click", () => {
  chrome.tabs.create({ url: "https://teams.microsoft.com/" });
});

chrome.tabs.query({ active: true, currentWindow: true }, ([tab]) => {
  const s = document.getElementById("status");
  if (!tab) return;
  if (tab.url && (tab.url.includes("meet.google.com") || tab.url.includes("teams."))) {
    s.textContent = "Active on this tab";
  } else {
    s.textContent = "Idle — open Meet or Teams";
  }
});
