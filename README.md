# Nagwa Session Builder (Chrome extension)

A small Chrome extension that runs the Nagwa Session Builder on SAT (`content-tools.nagwa.com`), QMS and Google Slides.
The extension itself is tiny and rarely changes. **The real code is `core/nsb-core.js` in this repo** - the extension downloads it from GitHub
when Chrome starts, every 5 minutes, whenever you open a tool tab and every time you open the side panel (button: **تحديث الكود من GitHub**).

## Install (once, per computer)
1. `git clone https://github.com/moazDEVwahdan/nagwa-session-builder-ext.git`
2. Chrome → `chrome://extensions` → turn **Developer mode** on → **Load unpacked** → choose the cloned folder.
3. Open the extension's **Details** → turn on **Allow User Scripts**  (Chrome 138 or newer).
4. Disable / delete the old Tampermonkey "Nagwa Session Builder" script, otherwise two copies run.
5. Click the extension icon → the side panel shows the code version and the open tool tabs.

## Update the code (what you do after changing it)
Edit `core/nsb-core.js`, raise `// NSB-CORE-VERSION x.y` on its first line, then `git commit` + `git push`.
Colleagues are told within 5 minutes (Chrome notification + NEW badge + a banner in the side panel). They press **تحديث الآن** (or **بعدين**), then reload the tool tab. A checkbox in the side panel turns on automatic updates.
Changes to the extension files themselves (`background.js`, ...) need `git pull` and the reload button on `chrome://extensions`.
