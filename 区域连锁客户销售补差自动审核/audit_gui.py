import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import openpyxl
from openpyxl.styles import Font
from collections import defaultdict
import threading
import os

class AuditApp:
    def __init__(self, root):
        self.root = root
        self.root.title("销售补差三方表格自动审核工具")
        self.root.geometry("700x550")
        self.root.resizable(False, False)
        
        self.table1_path = tk.StringVar()
        self.table2_path = tk.StringVar()
        self.table3_path = tk.StringVar()
        self.output_path = tk.StringVar()
        
        self.create_widgets()
        
    def create_widgets(self):
        title_label = tk.Label(self.root, text="销售补差三方表格自动审核", font=("Microsoft YaHei", 16, "bold"))
        title_label.pack(pady=15)
        
        frame = tk.Frame(self.root)
        frame.pack(pady=10, padx=20, fill="x")
        
        tk.Label(frame, text="表1 (数量基准):", width=15, anchor="w").grid(row=0, column=0, pady=8)
        tk.Entry(frame, textvariable=self.table1_path, width=50).grid(row=0, column=1, padx=5)
        tk.Button(frame, text="选择文件", command=self.select_table1, width=10).grid(row=0, column=2)
        
        tk.Label(frame, text="表2 (价格基准):", width=15, anchor="w").grid(row=1, column=0, pady=8)
        tk.Entry(frame, textvariable=self.table2_path, width=50).grid(row=1, column=1, padx=5)
        tk.Button(frame, text="选择文件", command=self.select_table2, width=10).grid(row=1, column=2)
        
        tk.Label(frame, text="表3 (待审核):", width=15, anchor="w").grid(row=2, column=0, pady=8)
        tk.Entry(frame, textvariable=self.table3_path, width=50).grid(row=2, column=1, padx=5)
        tk.Button(frame, text="选择文件", command=self.select_table3, width=10).grid(row=2, column=2)
        
        tk.Label(frame, text="输出路径:", width=15, anchor="w").grid(row=3, column=0, pady=8)
        tk.Entry(frame, textvariable=self.output_path, width=50).grid(row=3, column=1, padx=5)
        tk.Button(frame, text="选择位置", command=self.select_output, width=10).grid(row=3, column=2)
        
        self.run_button = tk.Button(self.root, text="开始审核", command=self.start_audit, 
                                     font=("Microsoft YaHei", 12), bg="#4CAF50", fg="white",
                                     width=15, height=2)
        self.run_button.pack(pady=15)
        
        self.status_text = scrolledtext.ScrolledText(self.root, width=80, height=15, font=("Consolas", 9))
        self.status_text.pack(pady=10, padx=20)
        
    def select_table1(self):
        path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if path:
            self.table1_path.set(path)
            
    def select_table2(self):
        path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if path:
            self.table2_path.set(path)
            
    def select_table3(self):
        path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if path:
            self.table3_path.set(path)
            
    def select_output(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel文件", "*.xlsx")])
        if path:
            self.output_path.set(path)
            
    def log(self, message):
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)
        self.root.update()
        
    def start_audit(self):
        if not self.table1_path.get() or not self.table2_path.get() or not self.table3_path.get():
            messagebox.showwarning("警告", "请先选择所有文件！")
            return
            
        self.run_button.config(state="disabled")
        thread = threading.Thread(target=self.run_audit)
        thread.start()
        
    def run_audit(self):
        try:
            self.log("=" * 60)
            self.log("开始执行销售补差三方表格自动审核")
            self.log("=" * 60)
            
            table1_path = self.table1_path.get()
            table2_path = self.table2_path.get()
            table3_path = self.table3_path.get()
            output_path = self.output_path.get()
            
            if not output_path:
                output_path = os.path.join(os.path.dirname(table3_path), "审核结果.xlsx")
                
            self.log("\n【第一步】加载数据...")
            
            df1 = pd.read_excel(table1_path, sheet_name="Sheet2")
            df1.columns = ['门店', '型号', '零售价', '数量']
            df1['门店'] = df1['门店'].astype(str).str.strip()
            df1['型号'] = df1['型号'].astype(str).str.strip()
            df1['数量'] = pd.to_numeric(df1['数量'], errors='coerce').fillna(0)
            self.log(f"表1加载完成: {len(df1)} 行")
            
            table1_qty = defaultdict(int)
            for _, row in df1.iterrows():
                key = (row['门店'], row['型号'])
                table1_qty[key] += int(row['数量'])
            self.log(f"表1汇总后: {len(table1_qty)} 个门店+型号组合")
            
            df2 = pd.read_excel(table2_path, sheet_name="区域连锁", header=1)
            df2 = df2[['型号', '大商最低零售价']].dropna(subset=['型号'])
            df2['型号'] = df2['型号'].astype(str).str.strip()
            df2['大商最低零售价'] = pd.to_numeric(df2['大商最低零售价'], errors='coerce').fillna(0)
            
            table2_price = dict(zip(df2['型号'], df2['大商最低零售价']))
            self.log(f"表2价格基准: {len(table2_price)} 个型号")
            
            wb = openpyxl.load_workbook(table3_path)
            original_sheets = wb.sheetnames
            self.log(f"表3包含工作表: {original_sheets}")
            
            red_font = Font(color='FF0000', bold=True)
            
            total_qty_diff = 0
            total_price_diff = 0
            all_qty_diff_list = []
            all_price_diff_list = []
            
            for sheet_name in original_sheets:
                self.log(f"\n正在审核工作表: {sheet_name}")
                
                df3 = pd.read_excel(table3_path, sheet_name=sheet_name, header=2)
                ws = wb[sheet_name]
                
                table3_qty = defaultdict(int)
                for idx in range(len(df3)):
                    store = str(df3.iloc[idx, 2]).strip() if pd.notna(df3.iloc[idx, 2]) else ""
                    model = str(df3.iloc[idx, 3]).strip() if pd.notna(df3.iloc[idx, 3]) else ""
                    actual_qty_val = df3.iloc[idx, 10]
                    actual_qty = int(actual_qty_val) if pd.notna(actual_qty_val) else 0
                    table3_qty[(store, model)] += actual_qty
                
                all_keys = set(table1_qty.keys()) | set(table3_qty.keys())
                
                qty_diff_summary = {}
                for key in all_keys:
                    t1_qty = table1_qty.get(key, 0)
                    t3_qty = table3_qty.get(key, 0)
                    if t1_qty != t3_qty:
                        qty_diff_summary[key] = (t3_qty, t1_qty)
                
                qty_results = []
                for idx in range(len(df3)):
                    store = str(df3.iloc[idx, 2]).strip() if pd.notna(df3.iloc[idx, 2]) else ""
                    model = str(df3.iloc[idx, 3]).strip() if pd.notna(df3.iloc[idx, 3]) else ""
                    key = (store, model)
                    
                    if key in qty_diff_summary:
                        actual_qty, standard_qty = qty_diff_summary[key]
                        total_qty_diff += 1
                        all_qty_diff_list.append({
                            '工作表': sheet_name,
                            '门店': store,
                            '型号': model,
                            '实际数量': actual_qty,
                            '基准数量': standard_qty
                        })
                        qty_results.append(f"差异：实际{actual_qty}，基准{standard_qty}")
                    else:
                        qty_results.append("无差异")
                
                price_results = []
                for idx in range(len(df3)):
                    model = str(df3.iloc[idx, 3]).strip() if pd.notna(df3.iloc[idx, 3]) else ""
                    actual_price_val = df3.iloc[idx, 13]
                    actual_price = actual_price_val if pd.notna(actual_price_val) else 0
                    
                    standard_price = table2_price.get(model, 0)
                    
                    if standard_price > 0:
                        if actual_price < standard_price:
                            total_price_diff += 1
                            all_price_diff_list.append({
                                '工作表': sheet_name,
                                '门店': df3.iloc[idx, 2],
                                '型号': model,
                                '实际价格': actual_price,
                                '基准价格': standard_price
                            })
                            price_results.append("超授权")
                        else:
                            price_results.append("价格无误")
                    else:
                        price_results.append("")
                
                for idx in range(len(df3)):
                    row_num = idx + 4
                    
                    qty_status = qty_results[idx]
                    price_status = price_results[idx]
                    
                    qty_cell = ws.cell(row=row_num, column=28, value=qty_status)
                    price_cell = ws.cell(row=row_num, column=29, value=price_status)
                    
                    if qty_status != "无差异":
                        qty_cell.font = red_font
                    
                    if price_status == "超授权":
                        price_cell.font = red_font
                
                ws.cell(row=3, column=28, value="数量核对结果")
                ws.cell(row=3, column=29, value="价格核对结果")
            
            wb.save(output_path)
            self.log(f"\n审核结果已保存至: {output_path}")
            
            self.log("\n" + "=" * 60)
            self.log("【审核汇总报告】")
            self.log("=" * 60)
            self.log(f"审核工作表数量: {len(original_sheets)}")
            self.log(f"数量差异: {total_qty_diff} 条")
            self.log(f"价格异常(超授权): {total_price_diff} 条")
            
            if all_qty_diff_list:
                self.log(f"\n【数量差异门店/型号】:")
                for item in all_qty_diff_list[:5]:
                    self.log(f"  {item['门店']} | {item['型号']} | 实际{item['实际数量']} vs 基准{item['基准数量']}")
                    
            if all_price_diff_list:
                self.log(f"\n【价格异常门店/型号】:")
                for item in all_price_diff_list[:5]:
                    self.log(f"  {item['门店']} | {item['型号']} | 实际{item['实际价格']} < 基准{item['基准价格']}")
            
            self.log("\n审核完成！")
            messagebox.showinfo("完成", f"审核完成！\n数量差异: {total_qty_diff} 条\n价格异常: {total_price_diff} 条\n\n结果已保存至:\n{output_path}")
            
        except Exception as e:
            self.log(f"\n错误: {str(e)}")
            messagebox.showerror("错误", f"审核失败: {str(e)}")
            
        finally:
            self.run_button.config(state="normal")

if __name__ == "__main__":
    root = tk.Tk()
    app = AuditApp(root)
    root.mainloop()
