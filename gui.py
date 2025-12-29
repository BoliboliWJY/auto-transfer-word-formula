import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import threading
import sys
import os

# 导入核心逻辑
from main import text_to_equation_pro

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Word公式转换器v1.0")
        self.root.geometry("500x400")
        
        # 1. 直接平铺，不搞什么美化Frame
        tk.Label(root, text="--- Word 公式处理工具 ---").pack()

        # 2. 文件选择
        f_frame = tk.Frame(root)
        f_frame.pack(fill="x")
        self.file_path = tk.StringVar()
        tk.Label(f_frame, text="路径:").pack(side="left")
        tk.Entry(f_frame, textvariable=self.file_path).pack(side="left", fill="x", expand=True)
        tk.Button(f_frame, text="...", command=self.select_file).pack(side="right")

        # 3. 输出文件夹
        o_frame = tk.Frame(root)
        o_frame.pack(fill="x")
        self.out_folder = tk.StringVar(value="result")
        tk.Label(o_frame, text="目录:").pack(side="left")
        tk.Entry(o_frame, textvariable=self.out_folder).pack(side="left", fill="x", expand=True)
        tk.Button(o_frame, text="...", command=self.select_folder).pack(side="right")

        # 4. 文件名
        n_frame = tk.Frame(root)
        n_frame.pack(fill="x")
        self.out_filename = tk.StringVar()
        tk.Label(n_frame, text="更名:").pack(side="left")
        tk.Entry(n_frame, textvariable=self.out_filename).pack(side="left", fill="x", expand=True)

        # 5. 按钮 - 去掉所有背景颜色，回到默认灰，甚至还要加点原始感
        self.run_btn = tk.Button(root, text="执行转换", command=self.start_task)
        self.run_btn.pack(pady=10)

        # 6. 日志区 - 使用最基础的文本框
        tk.Label(root, text="DEBUG LOG:").pack(anchor="w")
        self.log_area = scrolledtext.ScrolledText(root, height=10)
        self.log_area.pack(fill="both", expand=True)

        sys.stdout = Logger(self.log_area)

    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("Word", "*.docx")])
        if path:
            self.file_path.set(path)
            # 自动建议名称
            name = os.path.splitext(os.path.basename(path))[0]
            self.out_filename.set(f"{name}_NEW")

    def select_folder(self):
        path = filedialog.askdirectory()
        if path:
            self.out_folder.set(path)

    def start_task(self):
        file = self.file_path.get()
        out = self.out_folder.get()
        new_name = self.out_filename.get()
        if not file: return

        self.run_btn.config(state="disabled", text="RUNNING...")
        threading.Thread(target=self.run_logic, args=(file, out, new_name), daemon=True).start()

    def run_logic(self, file, out, new_name):
        try:
            text_to_equation_pro(file, out, new_name)
            print("> DONE.")
            messagebox.showinfo("OK", "完成")
        except Exception as e:
            print(f"> ERROR: {e}")
        finally:
            self.run_btn.config(state="normal", text="执行转换")

class Logger:
    def __init__(self, widget): self.widget = widget
    def write(self, m): self.widget.insert(tk.END, m); self.widget.see(tk.END)
    def flush(self): pass

if __name__ == "__main__":
    r = tk.Tk()
    App(r)
    r.mainloop()