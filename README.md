# construction-audit：公共工程查核委員紀錄表 AI 助手（Claude Skill）

版本：**v1.13（2026-12-11）**

查核委員在工地邊走邊用講的，講完說「查核結束」，AI 依工程會「查核委員紀錄表」的欄位分類成報告；確認沒問題說「定案」，AI 再把每條缺失對到工程會「查核品質缺失扣點紀錄表」的缺點代號，輸出 Word。

電腦（Claude Code）和手機／網頁（claude.ai）都能用。

## 說明影片

- 上集｜以前拿紙筆抄，現在一直講就好：https://youtube.com/shorts/eBqPL1kSTM0
- 下集｜講完說「定案」，查核紀錄表 Word 就出來（含安裝）：https://youtube.com/shorts/gUvC1xI9yts

## 三句話就會用

| 你說 | AI 做什麼 |
|---|---|
| 「工程查核」＋開始口述 | 只記錄，回「已記下」。講錯重講、重複都沒關係，照單全收 |
| 「查核結束」 | 切條、依欄位分類（機關／監造／廠商／施工品質／材料設備／安全衛生／進度／規劃設計／其他建議），每條並列「原話」與精簡的專業寫法，列出疑似重複、更正、閒聊請你確認去留。**這時還不加代號** |
| 「定案」 | 對缺點代號與情節（例 `4.02.01.06[M]`），套進查核委員紀錄表輸出 Word。沒把握的代號在 Word 裡是**紅字**，請人工確認；另存一份「原話對照」，事後查得到委員當時怎麼講 |

## 安裝

### 電腦：Claude Code

最簡單：直接跟 Claude Code 說「幫我從 https://github.com/AImaster888/construction-audit-skill 安裝技能」。

或手動把 `construction-audit` 資料夾整個複製到：

- Windows：`%USERPROFILE%\.claude\skills\`
- macOS／Linux：`~/.claude/skills/`

需要 Python 3 和 python-docx（`pip install python-docx`）。

### 手機／網頁：claude.ai

1. 到本頁右側 **Releases** 下載最新版的 `construction-audit-skill-v版號.zip`（不要用綠色 Code 按鈕的「Download ZIP」，那個多包一層資料夾，上傳會失敗）
2. claude.ai →「設定」→「功能」，開啟程式碼執行與檔案建立，並在「技能」上傳這個 zip
3. 手機 Claude App 用同一個帳號登入就能用，口述可以直接用語音輸入

## 內容

```
construction-audit/
├─ SKILL.md                         技能說明（AI 讀這份）
├─ scripts/fill_audit.py            套版程式
├─ scripts/build_code_table.py      官方扣點表換版時，重新產生代號表
├─ references/deduction-codes-114.10.md          扣點代號表，一般工程（651 條）
├─ references/deduction-codes-114.10-heritage.md  扣點代號表，文化資產修復工程（472 條）
└─ templates/audit-record-form-112.9.docx         查核委員紀錄表（112.9 版）
```

## 資料來源

- 查核委員紀錄表（112.9 版）、工程施工查核小組查核品質缺失扣點紀錄表（114.10 版）：行政院公共工程委員會公開表單
  - 扣點紀錄表入口：https://www.pcc.gov.tw/content/cp.aspx?n=9817A957332FAEDF
- 代號表由 `build_code_table.py` 從官方 docx 自動轉出，未手改

## 注意

- AI 對的缺點代號與情節只是**建議**，正式送出前請查核人員確認，紅字條目務必人工核對
- 工程會表單換版時，範本欄位位置可能改變，套版程式要重新對位

## 開發紀錄

技能怎麼一版一版改出來、怎麼用 AI 互相出題測試，見 [docs/開發紀錄.md](docs/開發紀錄.md)。

## 版本歷程

- **v1.13（2026-12-11）** 技能內檔名改英文，修正 claude.ai 儲存／上傳技能時出現「Zip file contains path with invalid characters」而裝不進去的問題；功能與內容不變
- **v1.12（2026-12-11）** 口語改成精簡的專業查核用語（刪口頭語、語氣詞），守三條紅線：不加沒講的事實、不改程度與範圍、不改對象；分類報告每條並列「原話／建議」由你確認；輸出 Word 時另存「原話對照」檔
- **v1.11（2026-12-09）** Codex 實測後修正：括號內代號與情節一律檢查（情節只能 [L]／[M]／[S]，規劃設計 7.xx 不帶情節），寫錯就不產檔；進度、分數的欄位名打錯會中止，不再默默漏掉內容；進度欄差值與異常說明並列；收集期間一律只回「已記下」，缺的基本資料等「查核結束」後再一次問；第七項列出範本完整項目與代號範圍；版本歷程寫進 SKILL.md
- **v1.10（2026-12-09）** 公開版首版：只附工程會查核委員紀錄表；三階段流程（收集 → 分類報告 → 定案後對代號產 Word）；情節判斷規則附例（現場實體結構缺失給 [M]、紀錄缺漏給 [L]、委員明講嚴重才 [S]）；電腦與 claude.ai 雲端環境都能輸出與驗證
