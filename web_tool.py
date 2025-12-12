import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import os

class ExcelToolApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 自动填充与统计工具 v2.0")
        self.root.geometry("600x750")

        # 变量存储
        self.source_path = tk.StringVar()
        self.template_path = tk.StringVar()
        
        # 输入框变量
        self.bl_no = tk.StringVar()      # 提单号 (A列)
        self.voyage_no = tk.StringVar()  # 航次号 (J列)
        self.weight_input = tk.StringVar() # 重量 (K列)

        self.create_widgets()

    def create_widgets(self):
        # 1. 文件选择区域
        grp_files = tk.LabelFrame(self.root, text="第一步 & 第二步：文件导入", padx=10, pady=10)
        grp_files.pack(fill="x", padx=10, pady=5)

        tk.Label(grp_files, text="信息文档 (源数据):").grid(row=0, column=0, sticky="w")
        tk.Entry(grp_files, textvariable=self.source_path, width=40).grid(row=0, column=1, padx=5)
        tk.Button(grp_files, text="选择文件", command=self.select_source).grid(row=0, column=2)

        tk.Label(grp_files, text="生成模板 (Target):").grid(row=1, column=0, sticky="w")
        tk.Entry(grp_files, textvariable=self.template_path, width=40).grid(row=1, column=1, padx=5)
        tk.Button(grp_files, text="选择文件", command=self.select_template).grid(row=1, column=2)

        # 2. 输入信息区域
        grp_inputs = tk.LabelFrame(self.root, text="第三步：输入固定信息", padx=10, pady=10)
        grp_inputs.pack(fill="x", padx=10, pady=5)

        tk.Label(grp_inputs, text="提单号 (填充A列):").grid(row=0, column=0, sticky="w")
        tk.Entry(grp_inputs, textvariable=self.bl_no).grid(row=0, column=1, sticky="w", padx=5, pady=2)

        tk.Label(grp_inputs, text="航次号 (填充J列):").grid(row=1, column=0, sticky="w")
        tk.Entry(grp_inputs, textvariable=self.voyage_no).grid(row=1, column=1, sticky="w", padx=5, pady=2)

        tk.Label(grp_inputs, text="重量 (填充K列):").grid(row=2, column=0, sticky="w")
        tk.Entry(grp_inputs, textvariable=self.weight_input).grid(row=2, column=1, sticky="w", padx=5, pady=2)
        tk.Label(grp_inputs, text="(注：此处为统一填充的固定值)", fg="gray").grid(row=2, column=2, sticky="w")

        # 3. 操作按钮
        btn_process = tk.Button(self.root, text="开始生成并统计", command=self.process_data, bg="#4CAF50", fg="white", font=("Arial", 12, "bold"), height=2)
        btn_process.pack(fill="x", padx=20, pady=15)

        # 4. 统计结果输出区域
        grp_output = tk.LabelFrame(self.root, text="统计结果 (无逗号，可直接复制)", padx=10, pady=10)
        grp_output.pack(fill="both", expand=True, padx=10, pady=5)

        self.txt_output = scrolledtext.ScrolledText(grp_output, height=10)
        self.txt_output.pack(fill="both", expand=True)

    def select_source(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if filename:
            self.source_path.set(filename)

    def select_template(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if filename:
            self.template_path.set(filename)

    def clean_currency(self, x):
        """清理并转换文本格式的数字/货币"""
        if pd.isna(x):
            return 0.0
        s = str(x).strip()
        s = s.replace(',', '').replace('¥', '').replace('$', '').replace(' ', '')
        try:
            return float(s)
        except ValueError:
            return 0.0

    def process_data(self):
        # 1. 验证输入
        if not self.source_path.get() or not self.template_path.get():
            messagebox.showerror("错误", "请先选择信息文档和模板文件！")
            return

        try:
            # ================= 读取源数据 =================
            df_sheet1 = pd.read_excel(self.source_path.get(), sheet_name=0) 
            try:
                df_sheet2 = pd.read_excel(self.source_path.get(), sheet_name=1)
            except IndexError:
                df_sheet2 = pd.DataFrame()
                self.log("警告: 未找到工作薄2 (Sheet2)，跳过Sheet2统计。")

            # ================= 统计逻辑 =================
            self.log("正在进行数据统计...")
            
            # Sheet 1: AG -> 32, AH -> 33
            col_ag_idx = 32
            col_ah_idx = 33
            
            total_count = 0 
            total_weight = 0 
            
            if df_sheet1.shape[1] > col_ah_idx:
                df_sheet1.iloc[:, col_ag_idx] = df_sheet1.iloc[:, col_ag_idx].apply(self.clean_currency)
                total_count = df_sheet1.iloc[:, col_ag_idx].sum()
                
                df_sheet1.iloc[:, col_ah_idx] = df_sheet1.iloc[:, col_ah_idx].apply(self.clean_currency)
                total_weight = df_sheet1.iloc[:, col_ah_idx].sum()
            else:
                self.log("错误: 信息文档Sheet1列数不足。")

            # Sheet 2: Q -> 16
            col_q_idx = 16
            total_amount = 0
            
            if not df_sheet2.empty and df_sheet2.shape[1] > col_q_idx:
                df_sheet2.iloc[:, col_q_idx] = df_sheet2.iloc[:, col_q_idx].apply(self.clean_currency)
                total_amount = df_sheet2.iloc[:, col_q_idx].sum()

            # 显示统计结果 (改进：去除逗号 format: .2f)
            result_text = (
                f"=== 统计结果 ===\n"
                f"工作薄1 AG列 (件数) 总和: {total_count:.2f}\n"
                f"工作薄1 AH列 (重量) 总和: {total_weight:.2f}\n"
                f"工作薄2 Q列 (金额) 总和: {total_amount:.2f}\n"
                f"=================\n"
            )
            self.txt_output.delete(1.0, tk.END)
            self.txt_output.insert(tk.END, result_text)
            
            # ================= 生成模板逻辑 =================
            self.log("正在生成导出文件...")
            
            wb = openpyxl.load_workbook(self.template_path.get())
            ws = wb.active 

            num_rows = len(df_sheet1)
            
            for i in range(num_rows):
                current_row = i + 2 
                
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=current_row, column=col)
                    base_cell = ws.cell(row=2, column=col) 
                    
                    target_cols = ['A', 'C', 'D', 'J', 'K', 'O', 'R']
                    col_letter = openpyxl.utils.get_column_letter(col)
                    
                    # 自动填充第2行的样式和值
                    if i > 0: 
                        cell.value = base_cell.value
                    
                    # A列 (提单号)
                    if col_letter == 'A':
                        cell.value = self.bl_no.get()
                    # J列 (航次号)
                    elif col_letter == 'J':
                        cell.value = self.voyage_no.get()
                    # K列 (重量)
                    elif col_letter == 'K':
                        cell.value = self.weight_input.get()
                    
                    # C列 <- 源 M (idx 12)
                    elif col_letter == 'C':
                        val = df_sheet1.iloc[i, 12]
                        cell.value = val if pd.notna(val) else ""
                    
                    # D列 <- 源 G (idx 6)
                    elif col_letter == 'D':
                        val = df_sheet1.iloc[i, 6]
                        cell.value = val if pd.notna(val) else ""
                        
                    # O列 <- 源 L (idx 11)
                    elif col_letter == 'O':
                        val = df_sheet1.iloc[i, 11]
                        cell.value = val if pd.notna(val) else ""
                        
                    # R列 <- 源 AH (idx 33)
                    elif col_letter == 'R':
                        val = df_sheet1.iloc[i, 33]
                        cell.value = val if pd.notna(val) else ""

            # 保存文件 (改进：自动以提单号命名)
            # 获取提单号并清理非法字符
            raw_name = self.bl_no.get().strip()
            # 替换Windows文件名非法字符
            safe_name = raw_name.translate(str.maketrans("", "", r'<>:"/\|?*'))
            
            default_filename = f"{safe_name}.xlsx" if safe_name else "output.xlsx"

            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx", 
                filetypes=[("Excel Files", "*.xlsx")],
                initialfile=default_filename # 自动填入建议的文件名
            )
            
            if save_path:
                wb.save(save_path)
                messagebox.showinfo("成功", f"文件已保存！\n路径: {save_path}")
                self.log(f"文件保存成功: {save_path}")

        except Exception as e:
            messagebox.showerror("错误", f"发生错误: {str(e)}")
            self.log(f"错误: {str(e)}")

    def log(self, msg):
        self.txt_output.insert(tk.END, msg + "\n")
        self.txt_output.see(tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToolApp(root)
    root.mainloop()