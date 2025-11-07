#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
繁體中文詞頻統計工具
支援 Word 文件和文字檔，輸出為 Excel 格式
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from collections import Counter
import jieba
import jieba.analyse
from docx import Document
import openpyxl
from openpyxl.styles import Font, Alignment


class WordFrequencyCounter:
    """詞頻統計主類別"""

    def __init__(self):
        # 設定 jieba 使用繁體中文
        jieba.set_dictionary('dict.txt.big')

    def read_txt_file(self, file_path):
        """讀取文字檔"""
        try:
            encodings = ['utf-8', 'big5', 'gbk', 'utf-16']
            for encoding in encodings:
                try:
                    with open(file_path, 'r', encoding=encoding) as f:
                        return f.read()
                except UnicodeDecodeError:
                    continue
            raise Exception("無法識別檔案編碼")
        except Exception as e:
            raise Exception(f"讀取文字檔失敗：{str(e)}")

    def read_word_file(self, file_path):
        """讀取 Word 檔案"""
        try:
            doc = Document(file_path)
            text = []
            for paragraph in doc.paragraphs:
                text.append(paragraph.text)
            return '\n'.join(text)
        except Exception as e:
            raise Exception(f"讀取 Word 檔案失敗：{str(e)}")

    def read_file(self, file_path):
        """根據副檔名選擇讀取方式"""
        ext = os.path.splitext(file_path)[1].lower()

        if ext in ['.txt', '.text']:
            return self.read_txt_file(file_path)
        elif ext in ['.doc', '.docx']:
            return self.read_word_file(file_path)
        else:
            raise Exception(f"不支援的檔案格式：{ext}")

    def count_word_frequency(self, text, min_word_len=2):
        """統計詞頻"""
        # 使用 jieba 分詞
        words = jieba.cut(text)

        # 過濾掉長度小於指定值的詞和標點符號
        filtered_words = []
        for word in words:
            word = word.strip()
            # 過濾空白、標點和單字
            if len(word) >= min_word_len and not word.isspace():
                # 排除純數字和純標點
                if not word.isdigit() and any('\u4e00' <= c <= '\u9fff' for c in word):
                    filtered_words.append(word)

        # 統計詞頻
        word_freq = Counter(filtered_words)
        return word_freq

    def save_to_excel(self, word_freq, output_path):
        """儲存結果到 Excel"""
        try:
            # 創建工作簿
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "詞頻統計"

            # 設定標題
            ws['A1'] = '詞'
            ws['B1'] = '次數'

            # 設定標題樣式
            header_font = Font(bold=True, size=12)
            header_alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].font = header_font
            ws['B1'].font = header_font
            ws['A1'].alignment = header_alignment
            ws['B1'].alignment = header_alignment

            # 寫入資料（按次數排序）
            sorted_words = sorted(word_freq.items(), key=lambda x: x[1], reverse=True)
            for idx, (word, count) in enumerate(sorted_words, start=2):
                ws[f'A{idx}'] = word
                ws[f'B{idx}'] = count

            # 調整欄寬
            ws.column_dimensions['A'].width = 20
            ws.column_dimensions['B'].width = 15

            # 儲存檔案
            wb.save(output_path)
            return True
        except Exception as e:
            raise Exception(f"儲存 Excel 失敗：{str(e)}")


class WordFrequencyGUI:
    """圖形介面"""

    def __init__(self, root):
        self.root = root
        self.root.title("繁體中文詞頻統計工具")
        self.root.geometry("600x400")
        self.root.resizable(False, False)

        self.counter = WordFrequencyCounter()
        self.input_file = None
        self.output_file = None

        self.create_widgets()

    def create_widgets(self):
        """建立界面元件"""
        # 標題
        title_label = tk.Label(
            self.root,
            text="繁體中文詞頻統計工具",
            font=("Arial", 16, "bold"),
            pady=20
        )
        title_label.pack()

        # 輸入檔案區域
        input_frame = tk.Frame(self.root, pady=10)
        input_frame.pack(fill=tk.X, padx=20)

        tk.Label(input_frame, text="輸入檔案：", width=10, anchor='w').pack(side=tk.LEFT)
        self.input_entry = tk.Entry(input_frame, width=40)
        self.input_entry.pack(side=tk.LEFT, padx=5)
        tk.Button(
            input_frame,
            text="選擇檔案",
            command=self.select_input_file,
            width=10
        ).pack(side=tk.LEFT)

        # 輸出檔案區域
        output_frame = tk.Frame(self.root, pady=10)
        output_frame.pack(fill=tk.X, padx=20)

        tk.Label(output_frame, text="輸出檔案：", width=10, anchor='w').pack(side=tk.LEFT)
        self.output_entry = tk.Entry(output_frame, width=40)
        self.output_entry.pack(side=tk.LEFT, padx=5)
        tk.Button(
            output_frame,
            text="選擇位置",
            command=self.select_output_file,
            width=10
        ).pack(side=tk.LEFT)

        # 最小詞長設定
        min_len_frame = tk.Frame(self.root, pady=10)
        min_len_frame.pack(fill=tk.X, padx=20)

        tk.Label(min_len_frame, text="最小詞長：", width=10, anchor='w').pack(side=tk.LEFT)
        self.min_len_var = tk.StringVar(value="2")
        tk.Spinbox(
            min_len_frame,
            from_=1,
            to=5,
            textvariable=self.min_len_var,
            width=10
        ).pack(side=tk.LEFT, padx=5)
        tk.Label(min_len_frame, text="個字元").pack(side=tk.LEFT)

        # 執行按鈕
        button_frame = tk.Frame(self.root, pady=20)
        button_frame.pack()

        tk.Button(
            button_frame,
            text="開始統計",
            command=self.process,
            width=15,
            height=2,
            bg="#4CAF50",
            fg="white",
            font=("Arial", 12, "bold")
        ).pack(side=tk.LEFT, padx=10)

        tk.Button(
            button_frame,
            text="清除",
            command=self.clear,
            width=15,
            height=2,
            bg="#f44336",
            fg="white",
            font=("Arial", 12, "bold")
        ).pack(side=tk.LEFT, padx=10)

        # 狀態列
        self.status_label = tk.Label(
            self.root,
            text="請選擇輸入檔案和輸出位置",
            relief=tk.SUNKEN,
            anchor=tk.W,
            pady=10
        )
        self.status_label.pack(fill=tk.X, side=tk.BOTTOM, padx=20, pady=10)

        # 說明文字
        info_text = "支援檔案格式：Word (.doc, .docx)、文字檔 (.txt)\n輸出格式：Excel (.xlsx)"
        info_label = tk.Label(
            self.root,
            text=info_text,
            justify=tk.LEFT,
            fg="gray"
        )
        info_label.pack(pady=10)

    def select_input_file(self):
        """選擇輸入檔案"""
        file_path = filedialog.askopenfilename(
            title="選擇輸入檔案",
            filetypes=[
                ("所有支援格式", "*.txt *.docx *.doc"),
                ("Word 文件", "*.docx *.doc"),
                ("文字檔", "*.txt"),
                ("所有檔案", "*.*")
            ]
        )
        if file_path:
            self.input_file = file_path
            self.input_entry.delete(0, tk.END)
            self.input_entry.insert(0, file_path)
            self.status_label.config(text=f"已選擇輸入檔案：{os.path.basename(file_path)}")

    def select_output_file(self):
        """選擇輸出檔案"""
        file_path = filedialog.asksaveasfilename(
            title="選擇輸出位置",
            defaultextension=".xlsx",
            filetypes=[
                ("Excel 檔案", "*.xlsx"),
                ("所有檔案", "*.*")
            ]
        )
        if file_path:
            self.output_file = file_path
            self.output_entry.delete(0, tk.END)
            self.output_entry.insert(0, file_path)
            self.status_label.config(text=f"已選擇輸出位置：{os.path.basename(file_path)}")

    def clear(self):
        """清除所有輸入"""
        self.input_entry.delete(0, tk.END)
        self.output_entry.delete(0, tk.END)
        self.input_file = None
        self.output_file = None
        self.min_len_var.set("2")
        self.status_label.config(text="已清除，請重新選擇檔案")

    def process(self):
        """執行處理"""
        # 檢查輸入
        if not self.input_file:
            messagebox.showerror("錯誤", "請選擇輸入檔案！")
            return

        if not self.output_file:
            messagebox.showerror("錯誤", "請選擇輸出位置！")
            return

        try:
            min_len = int(self.min_len_var.get())
        except ValueError:
            messagebox.showerror("錯誤", "最小詞長必須是數字！")
            return

        try:
            self.status_label.config(text="處理中，請稍候...")
            self.root.update()

            # 讀取檔案
            text = self.counter.read_file(self.input_file)

            # 統計詞頻
            word_freq = self.counter.count_word_frequency(text, min_word_len=min_len)

            if not word_freq:
                messagebox.showwarning("警告", "未找到符合條件的詞彙！")
                self.status_label.config(text="處理完成，但未找到符合條件的詞彙")
                return

            # 儲存結果
            self.counter.save_to_excel(word_freq, self.output_file)

            # 顯示統計資訊
            total_words = sum(word_freq.values())
            unique_words = len(word_freq)

            message = f"處理完成！\n\n總詞數：{total_words}\n不重複詞數：{unique_words}\n\n結果已儲存至：\n{self.output_file}"
            messagebox.showinfo("成功", message)
            self.status_label.config(text="處理完成！")

        except Exception as e:
            messagebox.showerror("錯誤", f"處理失敗：{str(e)}")
            self.status_label.config(text="處理失敗")


def main():
    """主程式"""
    root = tk.Tk()
    app = WordFrequencyGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
