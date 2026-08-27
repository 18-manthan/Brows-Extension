/**
 * MeetTranscript Pro — Content Script
 * Orchestrates platform detection, caption observation, transcript engine, and UI panel.
 *
 * IMPORTANT: We ONLY read visible, accessible caption DOM regions (aria-live, role="log",
 * known caption containers). No audio capture. No protected API access.
 *
 * Teams behaviour:
 *   - On call load, automatically clicks "Turn on live captions" so captions start.
 *   - Immediately hides the native caption box from view (via CSS off-screen trick).
 *   - The hidden caption DOM is still fully observed → transcript panel shows everything.
 */

(() => {
  if (window.__MTP_LOADED__) return;
  window.__MTP_LOADED__ = true;

  // ---------- Platform detection ----------
  const host = location.hostname;
  const PLATFORM = host.includes("meet.google.com")
    ? "meet"
    : host.includes("teams.")
    ? "teams"
    : null;
  if (!PLATFORM) return;

  // ---------- Noise / UI filtering ----------
  const BLACKLIST = [
    "mic",
    "microphone",
    "camera",
    "leave call",
    "leave meeting",
    "settings",
    "share screen",
    "present",
    "more options",
    "chat",
    "raise hand",
    "captions",
    "turn on captions",
    "turn off captions",
    "you",
    "participants",
    "people",
    "reactions",
    "mute",
    "unmute",
    "join now",
    "ask to join",
    "end call",
    "hang up",
  ];

  function isLikelyCaption(text) {
    if (!text) return false;
    const t = text.trim();
    if (t.length < 2) return false;
    if (t.length > MAX_CAPTION_TEXT_CHARS) return false;
    const lower = t.toLowerCase();
    for (const b of BLACKLIST) {
      if (lower === b || lower === b + "...") return false;
    }
    let score = 0;
    if (t.length > 12) score += 1;
    if (/[.!?,]/.test(t)) score += 1;
    if (/\s/.test(t)) score += 1;
    if (/^[A-Z0-9]/.test(t)) score += 0.5;
    return score >= 1.5;
  }

  // ---------- Transcript engine ----------
  const transcript = [];
  const recentByKey = new Map();
  const MERGE_WINDOW_MS = 3000;
  const RELATED_CAPTION_WINDOW_MS = 2 * 60 * 1000;
  const EXACT_DUPLICATE_WINDOW_MS = 15 * 60 * 1000;
  const SHORT_DUPLICATE_WINDOW_MS = 45 * 1000;
  const MAX_CAPTION_TEXT_CHARS = 20000;
  const MAX_TRANSCRIPT_ENTRY_CHARS = 800;
  const MIN_SPLIT_AT_SENTENCE_CHARS = 220;
  const RENDERED_TRANSCRIPT_LIMIT = 200;

  let captionsAttempted = false;
  let callActive = false;
  let transcriptDownloaded = false;
  let meetingStartedAt = null;
  let localUserName = "";
  let captionPushCount = 0;

  const knownParticipants = new Set();

  function normalize(s) {
    return s
      .toLowerCase()
      .replace(/\s+/g, " ")
      .replace(/[^\w\s]/g, "")
      .trim();
  }

  function sameSpeaker(a, b) {
    return normalize(a || "") === normalize(b || "");
  }

  function duplicateWindowFor(text) {
    return text.length < 16
      ? SHORT_DUPLICATE_WINDOW_MS
      : EXACT_DUPLICATE_WINDOW_MS;
  }

  function captionsOverlap(a, b) {
    if (!a || !b) return false;
    return (
      a.startsWith(b) ||
      b.startsWith(a) ||
      a.includes(b) ||
      b.includes(a)
    );
  }

  function wordKey(word) {
    if (word.length > 4 && word.endsWith("s")) return word.slice(0, -1);
    return word;
  }

  function wordsForCompare(text) {
    return normalize(text).split(/\s+/).filter(Boolean).map(wordKey);
  }

  function commonPrefixWordCount(aWords, bWords) {
    const limit = Math.min(aWords.length, bWords.length);
    let count = 0;

    while (count < limit && aWords[count] === bWords[count]) {
      count++;
    }

    return count;
  }

  function commonSuffixPrefixWordCount(aWords, bWords) {
    const limit = Math.min(aWords.length, bWords.length);

    for (let count = Math.min(80, limit); count >= 8; count--) {
      const aStart = aWords.length - count;
      let matches = true;

      for (let i = 0; i < count; i++) {
        if (aWords[aStart + i] !== bWords[i]) {
          matches = false;
          break;
        }
      }

      if (matches) return count;
    }

    return 0;
  }

  function mergeOverlappingCaptionText(existingText, incomingText) {
    const existingWords = wordsForCompare(existingText);
    const incomingWords = wordsForCompare(incomingText);
    const overlap = commonSuffixPrefixWordCount(existingWords, incomingWords);

    if (overlap < 8) return "";

    const incomingOriginalWords = incomingText.split(/\s+/).filter(Boolean);
    const addition = incomingOriginalWords.slice(overlap).join(" ");

    return addition ? existingText + " " + addition : existingText;
  }

  function captionsLookLikeSameRevision(a, b) {
    if (captionsOverlap(a, b)) return true;

    const aWords = wordsForCompare(a);
    const bWords = wordsForCompare(b);
    const shorter = Math.min(aWords.length, bWords.length);
    if (shorter < 8) return false;

    const commonPrefix = commonPrefixWordCount(aWords, bWords);
    return (
      (commonPrefix >= 8 &&
        commonPrefix >= Math.min(12, Math.ceil(shorter * 0.5))) ||
      commonSuffixPrefixWordCount(aWords, bWords) >= 8
    );
  }

  function lastSeenAt(entry) {
    return entry.updatedAt || entry.timestamp;
  }

  function findRelatedRecentCaption(speaker, clean, now) {
    const incomingNorm = normalize(clean);

    for (let i = transcript.length - 1; i >= 0; i--) {
      const entry = transcript[i];
      if (now - lastSeenAt(entry) > RELATED_CAPTION_WINDOW_MS) continue;
      if (!sameSpeaker(entry.speaker, speaker)) continue;

      if (captionsLookLikeSameRevision(normalize(entry.text), incomingNorm)) {
        return entry;
      }
    }

    return null;
  }

  function pruneRecentCaptionKeys(now) {
    recentByKey.forEach((entry, key) => {
      if (now - lastSeenAt(entry) > EXACT_DUPLICATE_WINDOW_MS) {
        recentByKey.delete(key);
      }
    });
  }

  function splitLongCaptionText(text) {
    const clean = text.replace(/\s+/g, " ").trim();
    if (clean.length <= MAX_TRANSCRIPT_ENTRY_CHARS) return [clean];

    const parts = [];
    const words = clean.split(" ");
    let current = "";

    for (const word of words) {
      const next = current ? current + " " + word : word;
      const canSplitAtSentence =
        next.length >= MIN_SPLIT_AT_SENTENCE_CHARS && /[.!?]$/.test(word);

      if (
        current &&
        next.length > MAX_TRANSCRIPT_ENTRY_CHARS &&
        current.length >= MIN_SPLIT_AT_SENTENCE_CHARS
      ) {
        parts.push(current);
        current = word;
      } else {
        current = next;
      }

      if (canSplitAtSentence && current.length >= MIN_SPLIT_AT_SENTENCE_CHARS) {
        parts.push(current);
        current = "";
      }
    }

    if (current) parts.push(current);
    return parts;
  }

  function processCaption({ speaker, text }) {
    const clean = text.replace(/\s+/g, " ").trim();
    if (!clean || clean.length > MAX_CAPTION_TEXT_CHARS) return;

    splitLongCaptionText(clean).forEach((part) => {
      pushCaption({ speaker, text: part });
    });
  }

  function getCurrentUserName() {
    if (localUserName) return localUserName;

    const author = document
      .querySelector('[data-tid="author"]')
      ?.textContent?.trim();

    if (author) {
      localUserName = author;
      return author;
    }

    return "User";
  }

  function isTeamsCallActive() {
    return !!(
      document.querySelector('[aria-label*="Leave"]') ||
      document.querySelector('[aria-label*="Hang up"]') ||
      document.querySelector('[data-tid="call-controls"]')
    );
  }

  function exportTranscript() {
    if (!transcript.length) return;

    const user = getSafeUserName();
    const stamp = formatDateTimeForFilename(meetingStartedAt || Date.now());

    download(`${user}-${stamp}.txt`, toText(), "text/plain");
  }

  function getTranscriptFilename(prefix = "meeting-transcript") {
    const cleanPrefix =
      prefix
        .replace(/[^\w\s-]/g, "")
        .trim()
        .replace(/\s+/g, "-")
        .toLowerCase() || "meeting-transcript";
    const stamp = formatDateTimeForFilename(meetingStartedAt || Date.now());

    return `${cleanPrefix}-${stamp}.txt`;
  }

  function formatDateTimeForFilename(value) {
    const d = new Date(value);
    const pad = (n) => String(n).padStart(2, "0");

    return (
      [d.getFullYear(), pad(d.getMonth() + 1), pad(d.getDate())].join("-") +
      "_" +
      [pad(d.getHours()), pad(d.getMinutes()), pad(d.getSeconds())].join("-")
    );
  }

  function setPanelMinimized(minimized) {
    if (!panel) return;

    panel.classList.toggle("mtp-min", minimized);

    const minBtn = panel.querySelector('[data-act="min"]');
    if (minBtn) {
      minBtn.textContent = minimized ? "Expand" : "Minimize";
      minBtn.title = minimized ? "Expand" : "Minimize";
    }
  }

  function expandPanel() {
    setPanelMinimized(false);
  }

  function getSafeUserName() {
    return (
      getCurrentUserName()
      .replace(/[^\w\s]/g, "")
      .replace(/\s+/g, "_") || "Meeting"
    );
  }

  function onCallStarted() {
    if (callActive) return;

    callActive = true;
    transcriptDownloaded = false;
    meetingStartedAt = Date.now();

    panel.style.display = "flex";
    expandPanel();
  }

  function onCallEnded() {
    if (!callActive) return;

    callActive = false;

    if (!transcriptDownloaded) {
      transcriptDownloaded = true;

      setTimeout(() => {
        exportTranscript();

        transcript.length = 0;
        recentByKey.clear();
        knownParticipants.clear();
        meetingStartedAt = null;

        renderTranscript();

        if (panel) {
          panel.style.display = "none";
        }
      }, 1000);
    }
  }
  function isMeetCallActive() {
    return !!(
      document.querySelector('[aria-label*="Leave call"]') ||
      document.querySelector('[aria-label*="Leave meeting"]') ||
      document.querySelector('[jsname="CQylAd"]')
    );
  }
  function trackParticipants() {
    const authors = document.querySelectorAll('[data-tid="author"]');

    authors.forEach((el) => {
      const name = el.textContent?.trim();

      if (!name) return;

      if (!knownParticipants.has(name)) {
        knownParticipants.add(name);
      }
    });
  }

  function pushCaption({ speaker, text }) {
    const clean = text.replace(/\s+/g, " ").trim();
    if (!isLikelyCaption(clean)) return;

    const key = normalize(speaker || "") + "|" + normalize(clean);
    const now = Date.now();
    captionPushCount++;

    if (captionPushCount % 100 === 0) {
      pruneRecentCaptionKeys(now);
    }

    const existing = recentByKey.get(key);
    if (existing && now - lastSeenAt(existing) < duplicateWindowFor(clean)) {
      existing.updatedAt = now;
      return;
    }

    const related = findRelatedRecentCaption(speaker || "", clean, now);
    if (related) {
      const relatedNorm = normalize(related.text);
      const cleanNorm = normalize(clean);
      const mergedText = mergeOverlappingCaptionText(related.text, clean);

      if (mergedText && mergedText.length > related.text.length) {
        related.text = mergedText;
        related.updatedAt = now;
        recentByKey.set(key, related);
        renderTranscript();
        save();
        return;
      }

      if (
        relatedNorm === cleanNorm ||
        relatedNorm.includes(cleanNorm) ||
        clean.length <= related.text.length
      ) {
        related.updatedAt = now;
        recentByKey.set(key, related);
        return;
      }

      related.text = clean;
      related.updatedAt = now;
      recentByKey.set(key, related);
      renderTranscript();
      save();
      return;
    }

    const last = transcript[transcript.length - 1];
    if (
      last &&
      sameSpeaker(last.speaker, speaker || last.speaker) &&
      now - last.timestamp < MERGE_WINDOW_MS
    ) {
      const lastNorm = normalize(last.text);
      const newNorm = normalize(clean);
      if (
        newNorm.startsWith(lastNorm) ||
        lastNorm.startsWith(newNorm) ||
        newNorm.includes(lastNorm) ||
        captionsLookLikeSameRevision(lastNorm, newNorm)
      ) {
        const mergedText = mergeOverlappingCaptionText(last.text, clean);
        last.text =
          mergedText || (clean.length > last.text.length ? clean : last.text);
        last.updatedAt = now;
        recentByKey.set(key, last);
        renderTranscript();
        save();
        return;
      }
    }

    const entry = {
      id: now + "-" + Math.random().toString(36).slice(2, 8),
      speaker: speaker || "",
      text: clean,
      timestamp: now,
      updatedAt: now,
      source: PLATFORM,
    };
    transcript.push(entry);
    recentByKey.set(key, entry);
    renderTranscript();
    save();
  }

  let saveTimer = null;
  function storageTranscript() {
    return transcript.map((entry) => ({
      speaker: entry.speaker,
      text: entry.text,
      timestamp: entry.timestamp,
      updatedAt: entry.updatedAt,
      source: entry.source,
    }));
  }

  function save() {
    if (saveTimer) return;
    saveTimer = setTimeout(() => {
      saveTimer = null;
      try {
        chrome.runtime.sendMessage({ type: "MTP_SAVE", transcript: storageTranscript() }, (res) => {
          const error = chrome.runtime.lastError?.message || res?.error;
          if (error) console.warn("MeetTranscript Pro save failed:", error);
        });
      } catch (_) {}
    }, 1000);
  }

  // ---------- Platform adapters ----------
  const adapters = {
    meet: {
      findRoots() {
        return [
          ...document.querySelectorAll(
            '[role="region"][aria-label="Captions"]'
          ),
        ];
      },
      extract(node) {
        const out = [];
      
        const rows = node.querySelectorAll(".nMcdL");
      
        rows.forEach(row => {
          const speaker =
            row.querySelector(".NWpY1d")?.textContent?.trim() || "";
      
          const text =
            row.querySelector(".ygicle")?.textContent?.trim() || "";
      
          if (!text) return;
      
          out.push({
            speaker,
            text,
          });
      
        });
      
        return out;
      }
    },
    teams: {
      findRoots() {
        const roots = new Set();
        document.querySelectorAll('[role="log"]').forEach((n) => roots.add(n));
        document
          .querySelectorAll('[aria-live="polite"], [aria-live="assertive"]')
          .forEach((n) => roots.add(n));
        document
          .querySelectorAll('[data-tid*="caption" i], [class*="caption" i]')
          .forEach((n) => {
            const liveRoot = n.closest(
              '[role="log"], [aria-live="polite"], [aria-live="assertive"]'
            );
            roots.add(liveRoot || n.parentElement || n);
          });
        return [...roots];
      },
      extract(node) {
        const out = [];

        const captions = node.querySelectorAll(
          '[data-tid="closed-caption-text"]'
        );

        const latest = captions[captions.length - 1];

        if (!latest) return out;

        const text = latest.textContent?.trim();

        if (!text) return out;

        const msg = latest.closest(".fui-ChatMessageCompact");

        const speaker =
          msg?.querySelector('[data-tid="author"]')?.textContent?.trim() || "";

        out.push({
          speaker,
          text,
        });

        return out;
      },
    },
  };

  // ---------- Scoped observer manager ----------
  const observers = new Map();
  let pendingFlush = null;
  const dirtyNodes = new Set();

  function flush() {
    pendingFlush = null;
    const adapter = adapters[PLATFORM];
    dirtyNodes.forEach((node) => {
      try {
        const items = adapter.extract(node);
        items.forEach(processCaption);
      } catch (e) {
        /* ignore */
      }
    });
    dirtyNodes.clear();
  }

  function scheduleFlush() {
    if (pendingFlush) return;
    pendingFlush = setTimeout(flush, 400);
  }

  function attachObservers() {
    const adapter = adapters[PLATFORM];
    const roots = adapter.findRoots();
    roots.forEach((root) => {
      if (observers.has(root)) return;
      const obs = new MutationObserver((muts) => {
        if (muts.length) dirtyNodes.add(root);
        scheduleFlush();
      });
      obs.observe(root, {
        childList: true,
        subtree: true,
        characterData: true,
      });
      observers.set(root, obs);
    });
  }

  function detachAll() {
    observers.forEach((o) => o.disconnect());
    observers.clear();
  }

  // ---------- Caption hide / show ----------
  let captionHidden = false;
  let hideStyleEl = null;

  // function hideCaptions() {
  //   if (hideStyleEl) return;
  //   hideStyleEl = document.createElement("style");
  //   hideStyleEl.id = "mtp-hide-captions";
  //   hideStyleEl.textContent = `
  //     [role="log"],
  //     [data-tid*="caption" i],
  //     [class*="caption" i] {
  //       position: fixed !important;
  //       top: -9999px !important;
  //       left: -9999px !important;
  //       width: 1px !important;
  //       height: 1px !important;
  //       overflow: hidden !important;
  //       clip: rect(0,0,0,0) !important;
  //       white-space: nowrap !important;
  //       pointer-events: none !important;
  //     }
  //   `;
  //   document.documentElement.appendChild(hideStyleEl);
  //   captionHidden = true;
  // }

  function hideCaptions() {
    if (hideStyleEl) return;
  
    hideStyleEl = document.createElement("style");
    hideStyleEl.id = "mtp-hide-captions";
  
    if (PLATFORM === "teams") {
      hideStyleEl.textContent = `
        [role="log"],
        [data-tid*="caption" i],
        [class*="caption" i] {
          position: fixed !important;
          top: -9999px !important;
          left: -9999px !important;
          width: 1px !important;
          height: 1px !important;
          overflow: hidden !important;
          pointer-events: none !important;
        }
      `;
    }
  
    if (PLATFORM === "meet") {
      hideStyleEl.textContent = `
      [role="region"][aria-label="Captions"] {
        position: fixed !important;
        top: -9999px !important;
        left: -9999px !important;
        width: 1px !important;
        height: 1px !important;
        overflow: hidden !important;
        pointer-events: none !important;
      }
    `;
    }
  
    document.head.appendChild(hideStyleEl);
    captionHidden = true;
  }

  function showCaptions() {
    if (hideStyleEl) {
      hideStyleEl.remove();
      hideStyleEl = null;
    }
    captionHidden = false;
  }


  // ---------- SPA navigation handling ----------
  let lastUrl = location.href;
  setInterval(() => {
    if (location.href !== lastUrl) {
      lastUrl = location.href;
      attachObservers();
    }
    // Periodic re-scan in case caption container mounts late
    attachObservers();
  }, 2500);

  // ---------- Speech Recognition fallback ----------
  const speech = {
    rec: null,
    running: false,
    wantOn: false,
    async start() {
      const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
      if (!SR) {
        alert(
          "Speech recognition is not supported in this browser. Use Chrome/Edge."
        );
        return false;
      }
      try {
        const stream = await navigator.mediaDevices.getUserMedia({
          audio: true,
        });
        stream.getTracks().forEach((t) => t.stop());
      } catch (e) {
        alert(
          "Microphone permission denied. Enable it for this site to transcribe without captions."
        );
        return false;
      }
      const rec = new SR();
      rec.continuous = true;
      rec.interimResults = true;
      rec.lang = navigator.language || "en-US";
      rec.onresult = (ev) => {
        for (let i = ev.resultIndex; i < ev.results.length; i++) {
          const res = ev.results[i];
          const text = (res[0]?.transcript || "").trim();
          if (!text) continue;
          if (res.isFinal) processCaption({ speaker: "You (mic)", text });
        }
      };
      rec.onerror = (e) => {
        if (speech.wantOn && e.error !== "not-allowed")
          setTimeout(() => speech.restart(), 500);
      };
      rec.onend = () => {
        speech.running = false;
        if (speech.wantOn) setTimeout(() => speech.restart(), 300);
      };
      this.rec = rec;
      this.wantOn = true;
      try {
        rec.start();
        this.running = true;
      } catch (_) {}
      return true;
    },
    restart() {
      if (!this.wantOn) return;
      try {
        this.rec && this.rec.start();
        this.running = true;
      } catch (_) {}
    },
    stop() {
      this.wantOn = false;
      this.running = false;
      try {
        this.rec && this.rec.stop();
      } catch (_) {}
    },
  };

  // ---------- UI Panel ----------
  let panel, listEl;

  function buildPanel() {
    const hideCaptionBtn =
      PLATFORM === "teams"
        ? `<button class="mtp-btn" data-act="hide-captions" title="Captions are auto-hidden">Show captions</button>`
        : "";

    panel = document.createElement("div");
    panel.id = "mtp-panel";
    panel.innerHTML = `
      <div id="mtp-header">
        <div id="mtp-title">
          <span class="mtp-dot"></span>
          MeetTranscript Pro
        </div>
        <div id="mtp-actions">
          ${hideCaptionBtn}
          <button class="mtp-btn" data-act="copy" title="Copy transcript">Copy</button>
          <button class="mtp-btn" data-act="export-txt" title="Export TXT">TXT</button>
          <button class="mtp-btn mtp-btn-primary" data-act="min" title="Minimize">Minimize</button>
        </div>
      </div>
      <div id="mtp-body">
        <div id="mtp-list"></div>
        <div id="mtp-empty">Waiting for captions. Transcript entries will appear here as speech is detected.</div>
      </div>
      <div id="mtp-resize"></div>
    `;
    document.documentElement.appendChild(panel);
    panel.style.display = "none";
    listEl = panel.querySelector("#mtp-list");

    // Drag
    const header = panel.querySelector("#mtp-header");
    let dragging = false,
      sx = 0,
      sy = 0,
      ox = 0,
      oy = 0;
    header.addEventListener("mousedown", (e) => {
      if (panel.classList.contains("mtp-min")) return;
      if (e.target.closest("button")) return;
      dragging = true;
      const r = panel.getBoundingClientRect();
      sx = e.clientX;
      sy = e.clientY;
      ox = r.left;
      oy = r.top;
      panel.style.right = "auto";
      e.preventDefault();
    });
    window.addEventListener("mousemove", (e) => {
      if (!dragging) return;
      panel.style.left = ox + e.clientX - sx + "px";
      panel.style.top = oy + e.clientY - sy + "px";
    });
    window.addEventListener("mouseup", () => (dragging = false));

    let isCapturing = true;

    panel.addEventListener("click", (e) => {
      if (panel.classList.contains("mtp-min")) {
        expandPanel();
        return;
      }

      const btn = e.target.closest("[data-act]");
      if (!btn) return;
      const act = btn.dataset.act;

      if (act === "min") {
        setPanelMinimized(true);
      } else if (act === "clear") {
        transcript.length = 0;
        recentByKey.clear();
        renderTranscript();
        save();
      } else if (act === "copy") {
        navigator.clipboard.writeText(toText()).catch(() => {});
        btn.textContent = "Copied";
        setTimeout(() => (btn.textContent = "Copy"), 1200);
      } else if (act === "export-txt") {
        download(
          getTranscriptFilename("meeting-transcript"),
          toText(),
          "text/plain"
        );
      } else if (act === "toggle-cap") {
        isCapturing = !isCapturing;
        btn.textContent = isCapturing ? "⏸" : "▶";
        if (isCapturing) attachObservers();
        else detachAll();
      } else if (act === "toggle-mic") {
        if (speech.running) {
          speech.stop();
          btn.textContent = "🎙 Mic";
          btn.style.background = "";
        } else {
          speech.start().then((ok) => {
            if (ok) {
              btn.textContent = "🔴 Mic";
              btn.style.background = "#7f1d1d";
            }
          });
        }
      } else if (act === "hide-captions") {
        if (captionHidden) {
          showCaptions();
          btn.textContent = "Hide captions";
          btn.style.background = "";
          btn.title = "Hide Teams captions from view (still captured)";
        } else {
          hideCaptions();
          btn.textContent = "Show captions";
          btn.style.background = "#1e3a5f";
          btn.title = "Show Teams captions again";
        }
      }
    });
  }

  function toText() {
    return transcript
      .map((e) => {
        const t = new Date(e.timestamp).toLocaleTimeString();
        return `[${t}] ${e.speaker ? e.speaker + ": " : ""}${e.text}`;
      })
      .join("\n");
  }

  function download(name, content, mime) {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  let renderScheduled = false;
  function renderTranscript() {
    if (renderScheduled) return;
    renderScheduled = true;
    requestAnimationFrame(() => {
      renderScheduled = false;
      if (!listEl) return;
      const empty = panel.querySelector("#mtp-empty");
      if (transcript.length === 0) {
        empty.style.display = "flex";
        listEl.innerHTML = "";
        return;
      }
      empty.style.display = "none";
      const slice = transcript.slice(-RENDERED_TRANSCRIPT_LIMIT);
      listEl.innerHTML = slice
        .map((e) => {
          const t = new Date(e.timestamp).toLocaleTimeString();
          return `<div class="mtp-item${
            e.speaker === "You (mic)" ? " mtp-source-mic" : ""
          }">
          <div class="mtp-item-header">
            ${
              e.speaker
                ? `<span class="mtp-speaker">${escapeHtml(e.speaker)}</span>`
                : `<span class="mtp-speaker mtp-speaker-unknown">Unknown</span>`
            }
            <span class="mtp-time">${t}</span>
          </div>
          <div class="mtp-text">${escapeHtml(e.text)}</div>
        </div>`;
        })
        .join("");

        
        const lastItem = listEl.lastElementChild;

        if (lastItem) {
          lastItem.scrollIntoView({
            block: "end",
            behavior: "smooth",
          });
        }
      listEl.scrollTop = listEl.scrollHeight;
    });
  }

  function escapeHtml(s) {
    return String(s).replace(
      /[&<>"']/g,
      (c) =>
        ({
          "&": "&amp;",
          "<": "&lt;",
          ">": "&gt;",
          '"': "&quot;",
          "'": "&#39;",
        }[c])
    );
  }

  function clickLanguageAndSpeech() {
    const items = [
      ...document.querySelectorAll(
        '[role="menuitem"], button, [role="button"]'
      ),
    ];

    const langItem = items.find((el) => {
      const text = (
        el.textContent ||
        el.getAttribute("aria-label") ||
        ""
      ).toLowerCase();

      return (
        text.includes("language and speech") ||
        text.includes("language & speech") ||
        text.includes("speech")
      );
    });

    if (langItem) {
      langItem.click();
      return true;
    }

    return false;
  }

  function waitForLiveCaptionButton(timeout = 10000) {
    return new Promise((resolve) => {
      const start = Date.now();

      const timer = setInterval(() => {
        const btn = document.querySelector(
          '[data-inp="closed-captions-button"]'
        );

        if (btn) {
          clearInterval(timer);
          resolve(btn);
          return;
        }

        if (Date.now() - start > timeout) {
          clearInterval(timer);
          resolve(null);
        }
      }, 300);
    });
  }

  let teamsMenuStyle = null;

  function hideTeamsMenus() {
    if (teamsMenuStyle) return;

    teamsMenuStyle = document.createElement("style");
    teamsMenuStyle.textContent = `
      .fui-MenuPopover,
[data-popover-open="true"] {
  position: fixed !important;
  left: -10000px !important;
  top: -10000px !important;
}
    `;

    document.head.appendChild(teamsMenuStyle);
  }

  function showTeamsMenus() {
    if (teamsMenuStyle) {
      teamsMenuStyle.remove();
      teamsMenuStyle = null;
    }
  }

  async function autoEnableCaptions() {
    const moreBtn = document.querySelector("#callingButtons-showMoreBtn");

    if (!moreBtn) return;

    // Hide menus before opening
    hideTeamsMenus();

    moreBtn.click();

    await new Promise((r) => setTimeout(r, 1000));

    if (!clickLanguageAndSpeech()) {
      showTeamsMenus();
      return;
    }

    const captionBtn = await waitForLiveCaptionButton();

    if (!captionBtn) {
      showTeamsMenus();
      return;
    }


    captionBtn.click();


    setTimeout(() => {
      hideCaptions(); // your existing caption hiding
      showTeamsMenus(); // restore Teams menus
    }, 1000);
  }

  async function autoEnableMeetCaptions() {
    const start = Date.now();
  
    while (Date.now() - start < 10000) {
      const captionBtn = document.querySelector(
        '[aria-label="Turn on captions"]'
      );
  
      if (captionBtn) {
  
        captionBtn.click();
  
  
        setTimeout(() => {
          hideCaptions();
        }, 1000);
  
        return true;
      }
  
      await new Promise(r => setTimeout(r, 500));
    }
  
  
    return false;
  }
  // ---------- Boot ----------
  function boot() {
    buildPanel();
    attachObservers();
    renderTranscript();
    // Auto-enable and hide Teams captions immediately on boot
    setInterval(() => {
      const active =
        PLATFORM === "teams"
          ? isTeamsCallActive()
          : isMeetCallActive();
    
      if (active && !callActive) {
        onCallStarted();
    
        if (!captionsAttempted) {
          captionsAttempted = true;
    
          setTimeout(() => {
            if (PLATFORM === "teams") {
              autoEnableCaptions();
            }
    
            if (PLATFORM === "meet") {
              autoEnableMeetCaptions();
            }
          }, 2000);
        }
      }
    
      if (active) {
        if (PLATFORM === "teams") {
          trackParticipants();
        }      }
    
      if (!active && callActive) {
        captionsAttempted = false;
        onCallEnded();
      }
    }, 2000);

  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot, { once: true });
  } else {
    boot();
  }
})();
