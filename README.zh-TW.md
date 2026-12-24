[English](README.md) · **繁體中文**

# deckkit

以前每次請 Claude 改投影片，它就再寫一支用完即丟的 python-pptx 腳本、重讀一次 XML，然後把每張投影片的圖都看一遍。`deck` 把這些雜事做成固定指令：模型讀一份簡短的 Markdown 摘要、寫一份小小的 YAML spec，只有規則檢查挑出毛病的投影片才開圖看。下面這份示範簡報，Markdown 摘要是 2 KB，它描述的投影片 XML 是 14 KB。

![八張示範投影片的縮圖總表：第 5 張兩個文字框疊在一起，第 7 張有個框偏出右側](docs/img/demo-sheet.png)

*`deck render --sheet` 產生的縮圖總表（LibreOffice 引擎）。簡報內容是虛構的，故意放了兩個錯。*

```
$ deck lint demo.pptx --pdf out/demo.pdf --png-dir out/png
S4 #3 info no-alt-text: #3 "Chart 2" (chart) has no alt text
S5 #3 warn overflow-pdf: #3 "TextBox 2": 6 rendered text span(s) outside its box (up to 2.22 in past the bottom edge), e.g. 'before the next build.'
S7 #4 error off-slide: #4 "TextBox 3" extends beyond the slide edge (right 1.67 in)
S8 #4 warn small-font: #4 "TextBox 3" has text at 9 pt < 12 pt: 'Dates assume no rework'
out/png/demo-05.png
out/png/demo-07.png
```

重點在最後兩行：只有第 5、7 張需要有人看。單純缺替代文字或字太小，不值得花一張圖。

## 流程

```mermaid
flowchart TD
  A["extract：複本<br/>轉成 Markdown"] --> B["模型寫 spec.yaml<br/>（不看圖）"]
  B --> C["apply、render、lint"]
  C -->|"只送有問題的投影片"| D["小模型先看<br/>拿不準才找主模型"]
  C --> E["diff，我同意<br/>才 push"]
  D --> E
```

全程在複本上做，只有 `push` 會碰到共用檔。這套流程寫在 [`skill/SKILL.md`](skill/SKILL.md)，是放在 `~/.claude/skills/deck/` 的 Claude skill。它刻意寫得很短，長的對照表要用到時才用 `deck help ops|review|engines|push` 叫出來。不需要判斷的步驟（apply、render、lint）可以連同確切指令丟給比較便宜的 agent 跑。

## 指令

| 指令 | 功能 |
|---|---|
| `extract` | 把 pptx 轉成精簡的 Markdown 或 JSON |
| `apply` | 執行 YAML 列出的編輯操作（改字、取代、移動、圖片、表格、調整順序、從別份簡報匯入、動畫等） |
| `lint` | 版面與文字檢查，12 條規則，不用模型 |
| `render` | 輸出 PDF、PNG 和縮圖總表 |
| `animate` | 依 plan 加上轉場和動畫 |
| `diff` | 逐張列出文字差異，以及哪些 zip 成員變了 |
| `check` | 檢查封裝：rels、id、會讓 PowerPoint 跳修復的內容、`--xsd` |
| `push` | 共用檔的 md5 跟你開工時一樣才覆蓋，而且先備份 |
| `md5` | 印出檔案的 md5 |
| `help` | 需要時才查的說明 |

任何指令加上 `--format json`，stdout 就只會有一個 JSON envelope（[`docs/cli-json.md`](docs/cli-json.md)）。`python -m deckkit` 等於 `deck`。完整的操作表和規則表在 [`DESIGN.md`](DESIGN.md)。

模型讀的是下面這種東西，不是 XML。座標單位是英吋，`anim:` 列出點擊順序：

```text
## S3 · layout "Title and Content" · 13.33x7.5in
title: Battery bank sizing
#2 "Title 1" (0.5,0.3 12.3x1.0) 32pt: Battery bank sizing
#5 "TextBox 4" (0.6,1.5 6.0x4.8) 18pt:
  - LFP 48 V, 100 Ah
  - VRLA 2x 12 V
#7 "Picture 6" picture (7.0,1.5 5.8x4.3) media/image3.png
#9 "Table 8" table 3x4:
  | a | b | c |
  ...
anim: [load] in #7 · [click 1] in #9, out #7  (static render overlays all steps)
notes: Speaker text...
```

## 真實簡報教我的三件事

**lint 把每一張都判成有問題。** 我的簡報習慣用一般文字框當標題，結果到處跳 `no-title`，第一份簡報 15 張全部被標記，整套做法也就沒意義了。規則修好之後只剩 2 張。

![規則修正前後：被標記的投影片 15 張降到 2 張、finding 68 降到 39、no-title 29 降到 2、overflow-pdf 16 降到 0](docs/img/lint-first-run.png)

**看起來被蓋住，其實沒事。** 第一次試跑回報有張照片蓋住爆炸圖。簡報沒有問題：那張照片有動畫，靜態輸出會把每一步全疊在一起。現在 `extract` 會印出 `anim:` 那行，看圖的模型也會先被告知哪幾張有動畫。

**macOS 版 PowerPoint 只肯直接開自己沙盒裡的檔案。** 把別處的檔案丟給它，macOS 就跳「Grant File Access」；如果 PowerPoint 本來就開著，這個卡住的對話框會讓之後的開檔一直回錯誤 -9074，直到有人去按。所以 `render` 先把簡報複製到 PowerPoint 容器裡一個本次專用的資料夾，在那裡匯出，再把 PDF 複製出來、刪掉資料夾。PowerPoint 是它自己開的，它才會關。

## 安裝

```
pip install -e .
deck --help
```

需要 Python 3.10 以上（python-pptx、lxml、PyMuPDF、PyYAML、Pillow、fontTools）。render 要有 Microsoft PowerPoint，草稿也可以用 LibreOffice 的 `soffice`（字型可能被替換，交出去之前請看 PowerPoint 匯出的版本）。除了 PowerPoint 後端，其他都是純 Python。這個後端在 macOS 走 `osascript`，在 Windows 走 PowerShell COM；**Windows 那條路徑從來沒有在 Windows 上跑過。**

## 它不會亂動你的簡報

- 輸入檔一律不改。結果寫到 `-o`，中間先寫暫存檔。
- 存檔前發現結果多了輸入檔原本沒有的封裝損壞，就拒絕寫出。
- 共用檔在你複製之後被人改過，`push` 會停下來；真的寫入時會留備份。
- 有問題或惡意的輸入，在解析之前就擋掉：加密檔或舊版 `.ppt`、zip 成員超過 10 000 個、單一成員超過 256 MiB、總量超過 512 MiB，或超過 10 MiB 的成員壓縮比大於 200:1。大小是照實際解壓出來的量算，zip header 造假沒有用。
- exit code：0 正常，1 有 finding 或拒絕寫入，2 用法錯誤或輸入檔讀不了。要看 traceback 就設 `DECKKIT_DEBUG=1`。

細節見 [`DESIGN.md`](DESIGN.md) 的 Input safety 一節。

## 測試

```
pytest
```

2026-12-24 在我的 Mac 上跑：700 個通過、20 個略過（機器有裝 LibreOffice；略過的需要真的 PowerPoint 或真實簡報）。測試只照 [`ACCEPTANCE.md`](ACCEPTANCE.md) 寫，看的是 CLI 和輸出檔；測試用的簡報都是當場生出來的，git 裡沒有二進位 fixture。

marker：`heavy` 需要 PowerPoint（設 `DECKKIT_HEAVY=1` 才跑），`soffice` 需要 LibreOffice。用真實簡報的測試讀 `DECKKIT_W38`、`DECKKIT_W43` 和 `DECKKIT_REAL_DECK`，沒設就略過。

## 還沒做的

- Windows 上的 render 驗證（在 Windows PC 跑 `pytest -m heavy`）還沒做。
- 手動進簡報模式檢查動畫這項我取消了（2026-10-22），太花人的時間。
- 不處理圖表和 SmartArt 內部資料的編輯；`duplicate` 和 `import` 會把它們整個複製過去。
- `replace` 不會跨段落比對，也不動欄位代碼和帶超連結的文字。

## 授權

授權 MIT，見 [LICENSE](LICENSE)，但不包含下面附帶的 XSD。

`deckkit/schemas/` 裡附帶的 XSD 版權屬 Ecma International，是 Ecma 隨 ECMA-376 標準免費散布的檔案（第 5 版，2016 年 12 月，Transitional schemas）；版權與專利政策請看 [`deckkit/schemas/README.md`](deckkit/schemas/README.md) 連到的 Ecma 頁面。
