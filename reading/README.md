# 異世界單字連載 — 設定與決策紀錄

另一個閱讀世界的設計請參閱 [現實世界閱讀規格](real-world.md)。

用 `json/english.json` 的單字庫，寫一部「穿越異世界 + 系統 + 打怪升級」的中英對照連載小說，
並附 ChatGPT 生圖用的像素風提示詞。本檔是每一章的寫作規格，新章節一律照這裡的規則寫。

決策日期：2026-12-24（經 grilling 逐題確認）

## 故事規格

| 項目 | 決定 |
|---|---|
| 單字範圍 | `json/english.json` 全部 9 個工作表（約 2,255 字） |
| 英文難度 | 國中進階～GEPT 初中級之間：可用關係子句、被動式、現在完成式 |
| 庫外單字 | 盡量只用最基本的字（go、see、big 等級），避免讀者遇到生字 |
| 篇幅 | 連載，一章 300～500 個英文字；單字數不設上限（見「基礎字處理」） |
| 中英對照 | **逐句**：英文一行，下一行接中文 |
| 單字註記 | 英文與中文對應詞都**加粗**；章末附單字總表 |
| 單字表欄位 | 單字、音標、詞性、中文、出處（工作表 · tag）——**一律從 json 查，不自行編造** |
| 變化形 | 時態／複數／比較級算「用到」（attacked、wolves、harder）；衍生字不算（discover ≠ discovery）；片語整組標 |
| 字義不符 | 單字庫收的意思與本文不同時：意思接近 → 照標，表格加「⚠️本文義：…」；完全不同的字（如 lie 說謊 vs 躺、iron 熨平 vs 鐵）→ 不標 |
| 不重複 | 每章盡量用前面章節**沒用過**的單字（見下方「已使用單字」） |
| 主角 | 第一人稱「我」，台灣國小六年級學生林庭宇（Tony Lin），外觀由 Claude 設計 |
| 系統 | 經典 RPG：等級、HP/MP、屬性（Power…）、任務（Quest）、獎勵；系統面板用英文 + 中文對照 |
| 基調 | 熱血爽文，節奏快；戰鬥**不血腥**（怪物被打倒化成光點消失） |

## 圖片提示詞規格

| 項目 | 決定 |
|---|---|
| 生圖工具 | ChatGPT，依角色卡與場景提示詞直接生成，存入 `reading/assets/` |
| 畫風 | 16-bit 像素風，SNES 時代 JRPG |
| 角色卡 | 主角、配角、敵人**第一次登場**時給固定外觀描述；之後每張圖原封不動沿用，確保長相一致。姿勢變化只換姿勢那一句 |
| 角色圖 | 直式 2:3 全身立繪（敵人可橫式）、透明 PNG，方便疊圖；原始洋紅底提示詞可改為透明背景 |
| 場景插圖 | 橫式 3:2；**不畫人物**，留空位讓網頁疊角色；張數不限，配合劇情插在故事對應位置（🎨 標記） |
| 提示詞語言 | 英文提示詞 + 一行中文說明 |

## 製作流程

1. 在對話裡貼出新章（故事 + 角色卡 + 場景提示詞 + 單字表），同時存成 `reading/chNN.md`。
2. 依提示詞生成場景圖與獨立角色立繪，分別存入 `reading/assets/backgrounds/`、`reading/assets/characters/`。
3. 整理成 `reading/chNN.json`，設定場景、對話、角色、動畫、戰鬥和獎勵事件，並加入 `reading/chapters.json`。
4. 共用 `reading.html` 播放器呈現劇情。第一章可執行 `node script/convert_reading.js` 由原稿重新生成 JSON。

## 玩家介面與玩法

- 劇情型 RPG，等級、裝備與任務按小說進度更新。
- 自動播放逐句中英字幕與朗讀，可暫停、前進、回看；朗讀預設英文，可切換英文加中文。
- 高亮單字點擊後顯示中文、音標、詞性並朗讀。其餘英文可點擊複製並開啟 Google 翻譯。
- 戰鬥使用本章已讀單字的中文選英文四選一；怪物強度決定答對次數。答錯時演出反擊、顯示答案，再出下一題。
- 首次依序解鎖章節，通關後可重播各章、各場景。提供劇情紀錄、獨立答題統計及錯題單字複習。
- 支援直向與橫向版面，閱讀進度及學習紀錄儲存在 `localStorage.reading`。

## 基礎字處理（第 17 題，已決定）

**只要是單字庫裡有的字，一律加粗並列進章末單字表**，不分基礎與否（「補充-1」的顏色、身體部位、
came/went/said 之類也照標）。因此每章實際單字數會超過 30～50 的目標（第 1 章 90 個），這是預期內的。

## 角色一覽

| 角色 | 首次登場 | 角色卡位置 |
|---|---|---|
| 林庭宇 Tony Lin（主角） | 第 1 章 | [ch01.md](ch01.md) 角色卡 #1 |
| 灰狼 Gray Wolf（敵人） | 第 1 章 | [ch01.md](ch01.md) 角色卡 #2 |

## 主角狀態（章末）

| 章 | Level | HP | MP | Power | 技能 | 裝備 |
|---|---|---|---|---|---|---|
| 1 | 2 | 50 | 20 | 5 | 無 | 鐵劍 Iron Sword |

## 已使用單字

- **第 1 章（90）**：school, Taiwan, fail the test, science, teacher, look at, said, hard,
  alone, felt, tired, unhappy, suddenly, storm, came, thunder, shake, lightning, hit, went, dark, eye,
  soft, grass, strange, forest, huge, purple, ask, myself, nervously, at once, blue, showed up,
  in front of, player, enter, system, active, power, video, game, believe, message, survive, first,
  attack, wild, wolf, understand, happen, heard, loud, noise, behind, gray, bush, red, sharp, scared,
  knew, run, pick up, heavy, hand, rushed, head, lost, turn into, disappear, smile, afraid of, avoided,
  bite, at a time, time, finally, last, fell, complete, cover, energy, arm, leg, always, opportunity,
  become, raise, toward, promise
