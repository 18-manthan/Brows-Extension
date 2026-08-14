# MeetTranscript Pro

Browser extension for showing a live transcript panel on Google Meet and Microsoft Teams by reading visible caption DOM. It does not capture meeting audio by default.

## Setup

1. Open Chrome or Edge.
2. Go to `chrome://extensions` or `edge://extensions`.
3. Turn on `Developer mode`.
4. Click `Load unpacked`.
5. Select this folder:

   `/home/cis/Desktop/teams-extension 1/extension`

6. Open Google Meet or Microsoft Teams and start or join a call.
7. Turn on captions if they are not enabled automatically. The transcript panel appears when a call is detected.

## Supported Sites

- `https://meet.google.com/*`
- `https://teams.microsoft.com/*`
- `https://teams.live.com/*`

## Notes

- Chrome/Edge may ask for site permissions when the extension runs on Meet or Teams.
- Captions must exist in the page for the transcript panel to capture them.
- The extension exports a transcript text file automatically when a detected call ends.
