# File Namer

Select one or more files on Windows or Android to see what each one contains and get a suggested file name. Reads text, PDF, Word, Excel and images (OCR) on the device.

- Windows: run `Start File Namer.bat`, open http://127.0.0.1:8767, then use Edge/Chrome "Install app". "Pick files" lets you rename in place; otherwise it saves a renamed copy.
- Android: host this folder on any HTTPS static host (for example GitHub Pages), open it in Chrome, and choose "Add to Home screen". Chrome 132+ on Android supports the file and folder pickers needed for in-place rename (not yet tested with this app). The app must be hosted on HTTPS first.
- Optional AI: in Settings, add an OpenAI-compatible endpoint, model and key for better summaries. The key stays in this browser only. Without it, built-in rules are used.
- Port: 8767.
