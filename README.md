# 繁體中文詞頻統計工具

一個簡單易用的繁體中文詞頻統計工具，支援 Word 文件和一般文字檔，可將統計結果輸出為 Excel 格式。

## 功能特色

- ✅ 支援多種輸入格式：Word (.doc, .docx)、文字檔 (.txt)
- ✅ 自動識別檔案編碼（UTF-8, Big5, GBK, UTF-16）
- ✅ 繁體中文分詞（使用 jieba 繁體字典）
- ✅ 輸出 Excel 格式 (.xlsx)
- ✅ 圖形化介面，操作簡單
- ✅ 可自訂最小詞長
- ✅ 自動排序（按詞頻由高到低）

## 系統需求

- Python 3.7 或以上版本
- Windows / macOS / Linux

## 安裝方式

### 方法一：安裝 Python 套件（推薦開發者）

1. 確保已安裝 Python 3.7+
2. 安裝所需套件：

```bash
pip install -r requirements.txt
```

### 方法二：使用 exe 執行檔（推薦一般使用者）

直接使用打包好的 `繁體中文詞頻統計工具.exe`，不需要安裝 Python。

## 使用方法

### 使用 Python 執行

```bash
python word_frequency_counter.py
```

### 使用 exe 執行檔

直接雙擊 `繁體中文詞頻統計工具.exe`

### 操作步驟

1. 點擊「選擇檔案」按鈕，選擇要分析的文件（Word 或文字檔）
2. 點擊「選擇位置」按鈕，指定輸出的 Excel 檔案路徑
3. 設定最小詞長（預設為 2 個字元）
4. 點擊「開始統計」按鈕
5. 完成後會顯示統計資訊，並自動儲存結果到 Excel

## 輸出格式

Excel 檔案包含兩欄：

| 欄位 | 說明 |
|------|------|
| A 欄 | 詞彙 |
| B 欄 | 出現次數 |

結果會按照詞頻由高到低排序。

## 打包成 exe 檔案

如果您想自己打包程式成 exe 檔案：

### 方法一：使用打包腳本（推薦）

```bash
python build_exe.py
```

### 方法二：手動使用 PyInstaller

1. 安裝 PyInstaller：

```bash
pip install pyinstaller
```

2. 執行打包指令：

```bash
pyinstaller --name=繁體中文詞頻統計工具 --onefile --windowed --clean word_frequency_counter.py
```

3. 打包完成後，執行檔位於 `dist/繁體中文詞頻統計工具.exe`

## 技術說明

### 使用的 Python 套件

- **jieba**：中文分詞工具，使用繁體字典
- **python-docx**：讀取 Word 文件
- **openpyxl**：產生 Excel 檔案
- **tkinter**：圖形介面（Python 內建）

### 專案結構

```
.
├── word_frequency_counter.py  # 主程式
├── requirements.txt           # Python 套件需求
├── build_exe.py              # 打包腳本
└── README.md                 # 說明文件
```

## 常見問題

### Q: 為什麼有些詞沒有被統計到？

A: 程式預設只統計長度 ≥ 2 的詞彙，且會過濾純數字和標點符號。您可以調整「最小詞長」參數。

### Q: 支援簡體中文嗎？

A: 程式主要針對繁體中文優化，但也可以處理簡體中文文件。

### Q: 可以處理多大的檔案？

A: 理論上沒有大小限制，但處理大型檔案可能需要較長時間。

### Q: exe 檔案太大？

A: PyInstaller 打包的檔案會包含 Python 執行環境和所有相依套件，檔案較大是正常現象。如需減小體積，可以考慮使用虛擬環境打包。

## 授權

本專案採用 MIT 授權。

## 作者

繁體中文詞頻統計工具

## 更新記錄

### v1.0.0 (2025-11-07)

- 首次發布
- 支援 Word 和文字檔輸入
- 支援 Excel 輸出
- 圖形化介面
- 繁體中文分詞
