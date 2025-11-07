# 快速開始指南

## 🚀 5 分鐘快速上手

### 步驟 1：安裝相依套件

```bash
pip install -r requirements.txt
```

### 步驟 2：執行程式

```bash
python word_frequency_counter.py
```

### 步驟 3：使用圖形介面

1. 點擊「選擇檔案」→ 選擇您的 Word 或文字檔
2. 點擊「選擇位置」→ 指定輸出的 Excel 檔案名稱
3. 點擊「開始統計」→ 完成！

---

## 📦 打包成 exe 檔案

### 方法一：自動打包（推薦）

```bash
python build_exe.py
```

完成後，exe 檔案會在 `dist/` 資料夾中。

### 方法二：手動打包

1. 安裝 PyInstaller：
```bash
pip install pyinstaller
```

2. 執行打包：
```bash
pyinstaller --name=繁體中文詞頻統計工具 --onefile --windowed --clean word_frequency_counter.py
```

3. 找到 exe 檔案：
```
dist/繁體中文詞頻統計工具.exe
```

---

## 💡 使用範例

### 範例 1：分析文字檔

準備一個文字檔 `sample.txt`：

```
繁體中文是一種美麗的文字。
繁體中文包含豐富的文化內涵。
學習繁體中文很有意義。
```

執行程式後，Excel 輸出：

| 詞 | 次數 |
|----|------|
| 繁體中文 | 3 |
| 文字 | 1 |
| 美麗 | 1 |
| 包含 | 1 |
| 豐富 | 1 |
| 文化 | 1 |
| 內涵 | 1 |
| 學習 | 1 |
| 意義 | 1 |

### 範例 2：分析 Word 文件

1. 準備一個 `.docx` 檔案
2. 使用程式選擇該檔案
3. 程式會自動讀取內容並統計詞頻

---

## ⚙️ 進階設定

### 調整最小詞長

在圖形介面中，可以調整「最小詞長」參數：

- **1 個字元**：會統計所有單字（包括「的」、「是」等）
- **2 個字元**：預設值，過濾單字
- **3 個字元**：只統計較長的詞彙

### 自訂分詞字典

如果需要自訂分詞，可以在程式碼中加入：

```python
import jieba
jieba.load_userdict("userdict.txt")
```

`userdict.txt` 格式：
```
自然語言處理 5
人工智慧 3
```

---

## 🛠️ 疑難排解

### 問題：無法執行程式

**解決方法**：
```bash
# 確認 Python 版本
python --version

# 重新安裝套件
pip install -r requirements.txt --upgrade
```

### 問題：中文顯示亂碼

**解決方法**：
- 確保檔案編碼為 UTF-8 或 Big5
- 程式會自動嘗試多種編碼

### 問題：Word 檔案無法讀取

**解決方法**：
- 確認是 `.docx` 格式（不是 `.doc`）
- 舊版 `.doc` 請先轉換成 `.docx`

### 問題：打包失敗

**解決方法**：
```bash
# 清除快取
pyinstaller --clean word_frequency_counter.py

# 或使用自動打包腳本
python build_exe.py
```

---

## 📝 完整指令參考

### 安裝

```bash
# 安裝所有相依套件
pip install -r requirements.txt

# 僅安裝必要套件
pip install jieba python-docx openpyxl

# 安裝打包工具
pip install pyinstaller
```

### 執行

```bash
# 執行程式
python word_frequency_counter.py

# 在背景執行（Linux/Mac）
python word_frequency_counter.py &

# 在背景執行（Windows）
start python word_frequency_counter.py
```

### 打包

```bash
# 自動打包
python build_exe.py

# 手動打包（基本）
pyinstaller --onefile word_frequency_counter.py

# 手動打包（完整）
pyinstaller --name=繁體中文詞頻統計工具 --onefile --windowed --clean word_frequency_counter.py

# 指定圖示（選用）
pyinstaller --name=繁體中文詞頻統計工具 --onefile --windowed --icon=icon.ico word_frequency_counter.py
```

---

## 🎯 下一步

- 閱讀完整的 [README.md](README.md)
- 查看原始碼 [word_frequency_counter.py](word_frequency_counter.py)
- 自訂分詞字典以提高準確度
- 修改程式碼以符合特定需求

---

**祝您使用愉快！** 🎉
