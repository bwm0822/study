# AGENTS.md

This file provides guidance to Codex (Codex.ai/code) when working with code in this repository.

## Project overview

A static, no-build PWA for studying English vocabulary and Chinese idioms/articles. There is no
framework and no bundler — every page is a single self-contained `.html` file with inline `<style>`
and `<script>`. Data comes from Excel workbooks in `docs/` that get converted to JSON once and served
as static files.

Pages:
- `index.html` — landing hub. Links to `english.html` / `chinese.html`, manages the service worker
  (update check/apply, enable/disable), holds app settings (pronunciation, special pronunciation
  overrides), and provides a raw `localStorage` inspector ("紀錄") plus GitHub Gist export/import for
  cross-device sync.
- `english.html` — English vocabulary app: word list ("normal" mode), spaced-style review mode, quiz
  mode, custom word add/edit (with auto-lookup via external dictionary/translation APIs), favorites,
  and pronunciation (Web Speech API).
- `chinese.html` — superset of `english.html`. It embeds essentially the same vocabulary engine
  (normal/review/quiz modes, storage helpers, custom words, favorites — copy-pasted, not shared) and
  additionally implements idiom (成語) study, article (文章) reading with idiom highlighting + TTS
  playback, and an error-correction (改錯) quiz, with zhuyin rendering.

## Commands

```bash
npm start                 # serve the static site (http-server) on http://localhost:8000
node script/run.js        # regenerate json/english.json and json/chinese.json from docs/*.xlsx
node script/convert_en.js # regenerate json/english.json and json/pronunciation-rules.json
node script/convert_ch.js # regenerate only json/chinese.json (成語/文章/改錯/特殊發音 + json/pronunciation.js data)
node script/encrypt-token-simple.js  # interactive encrypt/decrypt for the GitHub PAT baked into index.html
```

There is no test suite and no linter configured. `npm run convert` in `package.json` is stale (points
at a nonexistent `convert.js` at the repo root) — use `node script/run.js` instead.

## 圖片辨識與匯入對照

收到照片、截圖或掃描圖時，依共用的 [圖片辨識與題型匯入對照表](IMAGE-IMPORT.md) 判斷圖片類型、用途、匯入位置及對應技能。使用者已指定其他用途時，依當次要求處理。

## 英文單字與片語圖片匯入

收到英文單字表或片語表的照片、截圖或掃描圖時，依照 [import-gept-vocab-photos](.agents/skills/import-gept-vocab-photos/SKILL.md) 處理。

- 使用者指定「私測單」時，或未指定匯入位置且照片可辨識為同一系列的雙語核心單字與必背片語表時，直接整理到預覽。單字用 `Test N`，片語用 `Test N 片語`，兩者使用同一回次。優先採用指定回次，新一回未指定編號時查看工作表後接號。續頁沿用同一回次，回次或用途不明時先釐清。
- 全民英檢單字表未指定匯入位置時，先詢問是否匯入「全民英檢-補充1」，標題被裁掉但仍可辨識時也要詢問。使用者已指定匯入位置時，依指定位置整理預覽。
- 預覽列出本批所有欄位、標籤和筆數。收到表格確認後才追加到 `docs/english.xlsx` 的指定工作表，轉換網頁資料並在英文頁面驗證。驗證成功後依發布流程升版、分開提交匯入與版號變更，並推送至上游。

## 數學題庫匯入

使用者在專案對話中單獨輸入「匯入」時，直接執行下列流程：

1. 掃描 `math/` 下的 Markdown 檔，目的檔為 `math/小六數學題庫.md`。依檔名順序處理其餘檔案，保留來源檔。
2. 寫入前先驗證所有來源檔。沿用主題庫格式，確認每題有題號、標題、`分類：主分類 - 次分類`、難度、題目、答案、解法及標籤，分類欄與所屬標題一致，難度為基礎、進階或挑戰。若格式不符，回報檔名及題號或行號，整批暫停。
3. 依題目文字去重。比對時忽略空白及全形、半形標點差異。優先保留主題庫已有版本，同批重複題只收第一次出現者。僅改數字或情境的類題仍可收錄。
4. 新題加到對應次分類末尾，缺少的主分類或次分類依出現順序建在該層末尾。有新題時，依題庫顯示順序從 R001 連續重編，並驗證分類與編號後再寫入。沒有新題時保持目的檔原樣。
5. 回報新增與跳過數量。

## 新增數學試題 PDF

使用者提供新一回數學試題 PDF 時，直接依下列流程整合到 `math/數學題庫.pdf`，並更新 `math/數學題庫分類索引.md`：

1. 保留原始 PDF。逐頁核對題號、題幹、選項、數學記號與圖表。掃描頁轉為可搜尋、可選取的文字，圖表重繪為向量，去除手寫作答及批改痕跡。原稿有影響題意的文字或圖表無法辨識時，指出題號及疑點。
2. 沿用題庫版式，移除題號後的作答括號，保留選項的 `(A)` 到 `(D)`。題與題之間加細線，緊湊排版，避免把同一題拆到兩頁。試題與解答 PDF 均省略難度和分類標籤。
3. 依原題順序將新一回接到題庫末尾，延續 PDF 頁碼，保留既有回次的版面及頁碼。分類沿用索引判準，必要時新增分類。跨類題可列在多個分類，總題數與難度統計每題只計一次。
4. 依合併後的 PDF 頁碼更新索引，核對分類題數、整體題數及難度統計。逐頁檢視新版，確認題目及選項齊全、文字可選取、圖形維持向量，再更新題庫與索引。

數學頁面以回次和題號連接 `json/math.json` 的題目內容與 `math/數學題庫分類索引.md` 的難度及分類。分類章節標題決定單元與順序，表格決定每題的難度和分類。只調整難度或分類時，更新索引及其統計即可。

## 短除法排版

- 以第二回第 25 題為版型。算式整塊往內縮，除數放在左側，除數及左側直線逐列往右縮排，形成階梯。每一步在右側數字下畫一條橫線，最後一列只列出商。
- 網頁詳解的短除法表格使用 `layout: "shortDivision"`，沿用 `math.html` 的階梯樣式。PDF 詳解也採用相同版式。

## Architecture

### Data pipeline
`docs/*.xlsx` (成語.xlsx, 文章.xlsx, 改錯.xlsx, 特殊發音.xlsx, english.xlsx for English sheets) are
converted by `script/convert_en.js` / `script/convert_ch.js` into `json/english.json` and
`json/chinese.json`, which the HTML pages `fetch()` at runtime. `script/run.js` just runs both
converters in sequence. Re-run the converters after editing the source workbooks; the JSON files are
committed and are what the deployed app actually reads.

### Duplicated app logic (english.html vs chinese.html)
`chinese.html` was forked from `english.html` rather than importing shared code — the storage
helpers, quiz engine, word modal, custom-word CRUD, and pronunciation logic exist almost identically
in both files (same function names: `initQuizPanel`, `startQuiz`, `saveCustomWord`,
`getFavoriteFromStorage`, `initializeLocalStorage`, `migrateFromLegacy`, etc.). **Bug fixes or
behavior changes to the shared vocabulary engine generally need to be applied in both files.**

### localStorage schema & versioning
Each of the three HTML files independently defines `STORAGE_CONFIG.VERSION` (currently `'1.0'`) and
runs `initializeLocalStorage()` on load, which checks the `_storageVersion` marker key and calls
`migrateFromLegacy()` (first run) or `migrateVersion(from, to)` (version bump) to reshape old data.
Top-level `localStorage` keys:
- `setting` — global app settings (pronunciation rate, etc.)
- `english` — `{ favorite, quiz, customWords, quizSessions, ... }` for the English app
- `chinese` — Chinese app data
- `_gistId`, `_storageVersion` — internal, prefixed with `_` and excluded from user-facing
  import/export "reset" operations

Because the version constant is duplicated per file, a schema change must bump/update the migration
logic in `index.html`, `english.html`, and `chinese.html` together, or pages will disagree about the
current shape of `english`/`chinese` data.

`index.html`'s "紀錄" viewer (`showStorageRecords()` / `formatJSON()`) is a generic recursive
localStorage JSON viewer — it renders whatever is under each top-level key, including nested data
like `english.quizSessions`.

### Release version
Update the version shown in the homepage's About dialog (`showAbout()` in `index.html`) when
the user asks for a version update. Use today's date in the user's time zone in `YYYY.MM.DD`
format. The first update on a new date has no suffix. For subsequent updates on the same date,
append `.a`, then increment to `.b`, `.c`, and so on. For example, `2026.11.19` becomes
`2026.11.19.a`, then `2026.11.19.b` on the same day, and `2026.11.20` on the next day.
As part of the same release update, increment the patch number in `service-worker.js`'s
`CACHE_VERSION`. A request to update the release version authorizes both changes.

Entering `發布` by itself or invoking `$release-study` runs the release workflow in
`.agents/skills/release-study/SKILL.md`, including the release commit and push to the configured
upstream. A request limited to updating the version uses the version changes above.

### PWA / service worker
`service-worker.js` implements a cache-first strategy keyed by `CACHE_VERSION`. Changing the version
invalidates old caches on deploy. Ask for approval before changing `CACHE_VERSION` outside
an authorized release update. `self.skipWaiting()` is intentionally commented out so a new worker
sits in "waiting" state until the user confirms via the update UI in `index.html`
(`checkForUpdates()` / `updateApp()`, driven by a `SKIP_WAITING` postMessage). `manifest.json` sets
`start_url`/`scope` to `/study/`, so the app is expected to be served from a `/study/` subpath, not
the domain root.

### Cross-device sync
`index.html` can export/import the entire `localStorage` contents as a GitHub Gist
(`showExportDialog()` / `showImportDialog()`, `api.github.com/gists`). The PAT used for this is not
stored in plaintext — it's obfuscated in `ENCRYPTED_TOKEN` using a trivial char-code ±125 hex cipher
(`decryptToken()` in `index.html`, `script/encrypt-token-simple.js` is the paired CLI for
generating/reading it). This is obfuscation, not real security — treat `ENCRYPTED_TOKEN` as sensitive
and regenerate it with `script/encrypt-token-simple.js` when rotating the token.
