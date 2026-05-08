# CreatePPT

把 PDF 透過 **NotebookLM** 自動轉成設計過的 PPTX。流程：
PDF → （>12 頁就分塊）→ 各塊上傳 NotebookLM 生成 Slide Deck → 下載 .pptx → 去除 NotebookLM 浮水印 → 合併成單一 PPTX。

## 你需要先準備的東西

### 1. 自己的 NotebookLM 帳號

本工具會用你**自己**的 Google 帳號登入 NotebookLM 並建立 notebook、上傳 PDF、產生 slide deck。沒有你的帳號就無法使用。

- 去 https://notebooklm.google.com 確認你的 Google 帳號可以正常登入並建立 notebook
- 注意 NotebookLM 對於每個帳號有 notebook 與檔案數量上限（個人版約 100 本 notebook、每本 50 個 source）
- 建議先在網頁上手動建一個 notebook 確認帳號能正常使用

### 2. Python 套件

```bash
pip install pyyaml pypdf python-pptx PyMuPDF opencv-python pillow tqdm numpy notebooklm
```

> `notebooklm` 是第三方非官方 Python 套件，提供 CLI（`notebooklm login`、`list`、`create`…）與 SDK。本專案 `generate_ppt.py` 直接使用該套件的 SDK。

### 3. 複製 config 範例檔

```bash
cp config.yaml.example config.yaml
```

`config.yaml` 已被 gitignore 保護，你的私人客製化不會被推到 repo。改完之後跑下面的指令使用。

### 4. 登入 NotebookLM

第一次使用、或 cookie 過期時：

```bash
notebooklm login
```

會開瀏覽器讓你登入 Google 帳號，cookies 存在 `~/.notebooklm/storage_state.json`。之後 `generate_ppt.py` 用 `NotebookLMClient.from_storage()` 自動讀這份檔案。

碰到 `Authentication expired or invalid` 錯誤就重跑這條指令。

## 基本用法

把要轉的 PDF 放在專案目錄並命名 `input.pdf`，然後跑：

```bash
python3 generate_ppt.py
```

預設等同：
```bash
python3 generate_ppt.py --pdf input.pdf --config config.yaml --output output.pptx
```

### 所有 CLI 旗標

| 旗標 | 預設 | 說明 |
|---|---|---|
| `--pdf` | `input.pdf` | 輸入 PDF 路徑 |
| `--config` | `config.yaml` | 設計風格與規則設定檔 |
| `--output` | `output.pptx` | 最終合併後 PPTX 路徑 |
| `--keep-parts` | （關閉） | 保留中間 `_partNN.pptx` 檔不刪除 |

### 流程內部

1. 讀 `config.yaml` → 組成英文 prompt（角色、規則、字體、配色、輸出格式）
2. 若 PDF > 12 頁，每 12 頁切一塊（`MAX_PAGES_PER_CHUNK`）
3. **平行**對每一塊：建 notebook → 上傳 PDF → 呼叫 `generate_slide_deck` → 下載 .pptx → 用 OpenCV inpainting 去除 NotebookLM 右下角浮水印（`remover.py`）
4. 把所有 `output_partNN.pptx` 合併成單一 `output.pptx`，預設刪掉中間檔

> 提醒：NotebookLM API 偶爾會有限額或暫時性錯誤；一塊失敗會自動清掉那本 notebook 並 raise 例外。可重跑或加入重試。

## 改 `config.yaml` 變成自己喜歡的風格

**`config.yaml` 是這個工具最重要的設定檔，每個人都應該根據自己要做的簡報主題和風格客製化它**。預設配置是針對醫學/藥學 JACC-Inspra 風格設計的，做別的主題請務必修改。

### 主要要改的區段

#### `system_instructions.role` 與 `primary_directive`
描述角色和主要任務。`{pdf_name}` 會自動替換成實際輸入檔名。

```yaml
role: "Expert Medical Presentation Designer"   # 改成你的場域
primary_directive: "Read '{pdf_name}' and ..."
```

#### `strict_constraints`（規則）
約束 NotebookLM 的行為。預設規則：
- **rule_1**：1-to-1 頁面對映（PDF N 頁 → PPTX 必須剛好 N 張），禁止合併或拆分
- **rule_2**：每張內文濃縮到 ~90%（85–95%），輕度修飾
- **rule_3**：所有數據（百分比、p value、CI、HR、年份、藥名…）逐字保留，凌駕 rule_2
- **rule_4 / rule_5**：禁止任何陰影、發光、反射、3D 效果；扁平設計
- **rule_6**：標題粗體
- **rule_7**：稠密例外 — 非表格內文 > 50 字時，濃縮到 70%（65–75%）
- **rule_8**：移除產品商標、® / ™ 符號、品牌 logo、裝飾性品牌圖案

不需要的就刪掉，要新加就在後面繼續加 `rule_N`。

#### `slide_deck.typography` 字體
```yaml
title_font_size: 28
title_bold: true
body_font_size: 20
english_font: Source Sans Pro
chinese_font: Noto Sans CJK
```

#### `slide_deck.design_style` 配色
這是視覺風格核心。改色碼即可：
```yaml
primary_heading_color: "#2C2C2C"      # 標題深色
highlight_color_stats: "#E89B3C"      # 統計數據強調色
highlight_color_structural: "#8B7355" # 次要強調色
accent_color: "#E89B3C"
chart_bar_color: "#E89B3C"            # 圖表 bar
header_background_gradient_start: "#6B5D52"  # header 漸層左
header_background_gradient_end: "#A89A8C"    # header 漸層右
table_header_background: "#8B7868"
```

`effects:` 區塊把 shadows / glow / reflection / bevel 等都關掉，配合 rule_4 雙重保險。

#### `output_format_template`
NotebookLM 內部用來組織每張投影片的 Markdown 模板，通常不用改。

### 改完後驗證 prompt

不確定 NotebookLM 會收到什麼指令？可以先預覽：

```bash
python3 -c "
import yaml
from generate_ppt import build_prompt
with open('config.yaml') as f:
    cfg = yaml.safe_load(f)
print(build_prompt(cfg, pdf_name='input.pdf'))
"
```

## 檔案說明

| 檔案 | 用途 |
|---|---|
| `generate_ppt.py` | 主程式：build prompt、切 PDF、呼叫 NotebookLM、合併、清浮水印 |
| `remover.py` | 用 OpenCV inpainting 移除 PPTX 內每張投影片右下角的 NotebookLM 浮水印 |
| `config.yaml` | 風格與規則設定檔（**每個人都要客製**） |

## 常見問題

**Q: NotebookLM 沒按照 rule_1 嚴格 1-to-1 怎麼辦？**
A: NotebookLM 對 prompt 約束的遵守度本身有限，特別是 PDF 頁數 > 12 切 chunk 後每塊獨立處理。可以多跑幾次、或在 `process_chunk` 裡把該 chunk 實際頁數動態注入 prompt（"This chunk contains exactly K pages, output exactly K slides"）。

**Q: 浮水印移除失敗？**
A: `remover.py` 是針對 NotebookLM 右下角浮水印的位置和形狀調過參數，如果 NotebookLM 換了浮水印樣式就要更新 `WatermarkConfig`（`search_margin_x/y`、`pixel_threshold`、`min_watermark_area` 等）。

**Q: 想要保留中間檔對照？**
A: 加 `--keep-parts`，會留下 `output_part01.pptx`、`output_part02.pptx`…等。

**Q: 認證一直過期？**
A: NotebookLM 的 cookies 約幾天到幾週會失效，重跑 `notebooklm login` 即可。
