import tkinter as tk
from tkinter import ttk
import customtkinter as ctk
from tkinter import messagebox
import json
import os
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn

# 设置外观主题
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class EtNoteApp:
    def __init__(self):
        self.root = ctk.CTk()
        self.root.title("EtNote - English Translation Note")
        self.root.geometry("1280x720")
        
        # 数据存储路径
        self.data_file = "etnote_data.json"
        self.settings_file = "etnote_settings.json"
        self.data = self.load_data()
        self.settings = self.load_settings()
        
        # 创建主框架
        self.create_widgets()
        self.update_preview()
        
        # 绑定关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
    
    def load_data(self):
        """从JSON文件加载数据"""
        if os.path.exists(self.data_file):
            with open(self.data_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        return []
    
    def save_data(self):
        """保存数据到JSON文件"""
        with open(self.data_file, 'w', encoding='utf-8') as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)
    
    def load_settings(self):
        """加载设置"""
        default_settings = {
            "default_grade": "高三",
            "default_exam_type": "月考",
            "default_term": "上学期"
        }
        if os.path.exists(self.settings_file):
            with open(self.settings_file, 'r', encoding='utf-8') as f:
                settings = json.load(f)
                # 确保所有默认设置都存在
                for key, value in default_settings.items():
                    if key not in settings:
                        settings[key] = value
                return settings
        return default_settings
    
    def save_settings(self):
        """保存设置到JSON文件"""
        with open(self.settings_file, 'w', encoding='utf-8') as f:
            json.dump(self.settings, f, ensure_ascii=False, indent=2)
    
    def create_widgets(self):
        """创建界面组件"""
        # 主框架分为左右两部分
        main_frame = ctk.CTkFrame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 左侧录入区域
        left_frame = ctk.CTkFrame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 5), expand=False)
        
        # 右侧数据显示区域
        right_frame = ctk.CTkFrame(main_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        
        # 索引信息框架
        index_frame = ctk.CTkFrame(left_frame)
        index_frame.pack(pady=10, padx=10, fill=tk.X)
        
        ctk.CTkLabel(index_frame, text="索引信息", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
        
        # 年份
        year_frame = ctk.CTkFrame(index_frame)
        year_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(year_frame, text="年份:", width=60).pack(side=tk.LEFT, padx=5)
        self.year_var = ctk.StringVar()
        ctk.CTkEntry(year_frame, textvariable=self.year_var, width=100).pack(side=tk.LEFT, padx=5)
        
        # 地区
        region_frame = ctk.CTkFrame(index_frame)
        region_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(region_frame, text="地区:", width=60).pack(side=tk.LEFT, padx=5)
        self.region_var = ctk.StringVar()
        ctk.CTkEntry(region_frame, textvariable=self.region_var, width=100).pack(side=tk.LEFT, padx=5)
        
        # 学校
        school_frame = ctk.CTkFrame(index_frame)
        school_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(school_frame, text="学校:", width=60).pack(side=tk.LEFT, padx=5)
        self.school_var = ctk.StringVar()
        ctk.CTkEntry(school_frame, textvariable=self.school_var, width=140).pack(side=tk.LEFT, padx=5)
        
        # 年级
        grade_frame = ctk.CTkFrame(index_frame)
        grade_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(grade_frame, text="年级:", width=60).pack(side=tk.LEFT, padx=5)
        self.grade_var = ctk.StringVar(value=self.settings["default_grade"])
        grade_options = ["高一", "高二", "高三"]
        ctk.CTkComboBox(grade_frame, values=grade_options, variable=self.grade_var, width=100).pack(side=tk.LEFT, padx=5)
        
        # 考试类型
        exam_frame = ctk.CTkFrame(index_frame)
        exam_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(exam_frame, text="考试:", width=60).pack(side=tk.LEFT, padx=5)
        self.exam_type_var = ctk.StringVar(value=self.settings["default_exam_type"])
        exam_options = ["月考", "期中", "期末", "一模", "二模"]
        ctk.CTkComboBox(exam_frame, values=exam_options, variable=self.exam_type_var, width=100).pack(side=tk.LEFT, padx=5)
        
        # 学期
        term_frame = ctk.CTkFrame(index_frame)
        term_frame.pack(fill=tk.X, padx=5, pady=2)
        ctk.CTkLabel(term_frame, text="学期:", width=60).pack(side=tk.LEFT, padx=5)
        self.term_var = ctk.StringVar(value=self.settings["default_term"])
        term_options = ["上学期", "下学期"]
        ctk.CTkComboBox(term_frame, values=term_options, variable=self.term_var, width=100).pack(side=tk.LEFT, padx=5)
        
        # 题目内容框架
        content_frame = ctk.CTkFrame(left_frame)
        content_frame.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)
        
        ctk.CTkLabel(content_frame, text="题目内容", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
        
        # 中文题干
        ctk.CTkLabel(content_frame, text="中文题干:").pack(anchor=tk.W, padx=5)
        self.chinese_text = ctk.CTkTextbox(content_frame, height=80)
        self.chinese_text.pack(fill=tk.X, padx=5, pady=2)
        self.chinese_text.bind("<KeyRelease>", lambda e: self.update_preview())
        
        # 提示词
        ctk.CTkLabel(content_frame, text="提示词/考点词:").pack(anchor=tk.W, padx=5)
        self.hint_text = ctk.CTkEntry(content_frame)
        self.hint_text.pack(fill=tk.X, padx=5, pady=2)
        self.hint_text.bind("<KeyRelease>", lambda e: self.update_preview())
        
        # 英文译文
        ctk.CTkLabel(content_frame, text="英文译文:").pack(anchor=tk.W, padx=5)
        self.english_text = ctk.CTkTextbox(content_frame, height=80)
        self.english_text.pack(fill=tk.X, padx=5, pady=2)
        self.english_text.bind("<KeyRelease>", lambda e: self.update_preview())
        
        # 实时预览
        preview_frame = ctk.CTkFrame(left_frame)
        preview_frame.pack(pady=10, padx=10, fill=tk.X)
        
        ctk.CTkLabel(preview_frame, text="实时预览", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
        self.preview_text = ctk.CTkTextbox(preview_frame, height=60, state="disabled")
        self.preview_text.pack(fill=tk.X, padx=5, pady=2)
        
        # 按钮区域
        button_frame = ctk.CTkFrame(left_frame)
        button_frame.pack(pady=10, padx=10, fill=tk.X)
        
        self.add_button = ctk.CTkButton(button_frame, text="添加记录", command=self.add_record)
        self.add_button.pack(fill=tk.X, pady=5)
        
        self.export_button = ctk.CTkButton(button_frame, text="导出Word文档", command=self.export_to_word)
        self.export_button.pack(fill=tk.X, pady=5)
        
        # 设置按钮
        self.settings_button = ctk.CTkButton(button_frame, text="设置", command=self.open_settings)
        self.settings_button.pack(fill=tk.X, pady=5)
        
        # 右侧数据显示区域
        list_label_frame = ctk.CTkFrame(right_frame)
        list_label_frame.pack(fill=tk.X, padx=5, pady=5)
        ctk.CTkLabel(list_label_frame, text="数据列表", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=5)
        
        # Treeview
        columns = ('序号', '年份', '地区', '考试类型', '年级', '中文题干', '提示词')
        self.tree = ttk.Treeview(right_frame, columns=columns, show='headings', height=15)
        
        # 设置列标题
        for col in columns:
            self.tree.heading(col, text=col)
        
        # 设置列宽
        self.tree.column('序号', width=50)
        self.tree.column('年份', width=60)
        self.tree.column('地区', width=80)
        self.tree.column('考试类型', width=80)
        self.tree.column('年级', width=60)
        self.tree.column('中文题干', width=200)
        self.tree.column('提示词', width=100)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(right_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=5)
        
        # 删除按钮
        delete_frame = ctk.CTkFrame(right_frame)
        delete_frame.pack(fill=tk.X, padx=5, pady=5)
        self.delete_button = ctk.CTkButton(delete_frame, text="删除选中项", command=self.delete_selected)
        self.delete_button.pack(fill=tk.X, pady=5)
        
        # 刷新列表
        self.refresh_list()
    
    def update_preview(self):
        """更新实时预览"""
        chinese = self.chinese_text.get("1.0", tk.END).strip()
        hint = self.hint_text.get().strip()
        
        if chinese and hint:
            preview_str = f"[{self.year_var.get()}{self.region_var.get()}高{self.grade_var.get()[1:]}{self.exam_type_var.get()}] {chinese} ({hint})"
        elif chinese:
            preview_str = f"[{self.year_var.get()}{self.region_var.get()}高{self.grade_var.get()[1:]}{self.exam_type_var.get()}] {chinese}"
        else:
            preview_str = f"[{self.year_var.get()}{self.region_var.get()}高{self.grade_var.get()[1:]}{self.exam_type_var.get()}]"
        
        self.preview_text.configure(state="normal")
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.insert("1.0", preview_str)
        self.preview_text.configure(state="disabled")
    
    def add_record(self):
        """添加记录"""
        # 获取输入值
        year = self.year_var.get().strip()
        region = self.region_var.get().strip()
        school = self.school_var.get().strip()
        grade = self.grade_var.get().strip()
        exam_type = self.exam_type_var.get().strip()
        term = self.term_var.get().strip()
        chinese = self.chinese_text.get("1.0", tk.END).strip()
        hint = self.hint_text.get().strip()
        english = self.english_text.get("1.0", tk.END).strip()
        
        # 验证必填字段
        if not year or not region or not chinese or not hint or not english:
            messagebox.showerror("错误", "年份、地区、中文题干、提示词和英文译文不能为空！")
            return
        
        # 添加到数据列表
        record = {
            "year": year,
            "region": region,
            "school": school,
            "grade": grade,
            "exam_type": exam_type,
            "term": term,
            "chinese": chinese,
            "hint": hint,
            "english": english
        }
        
        self.data.append(record)
        self.save_data()
        self.refresh_list()
        
        # 清空输入框
        self.clear_inputs()
        messagebox.showinfo("成功", "记录已添加！")
    
    def clear_inputs(self):
        """清空输入框"""
        self.year_var.set("")
        self.region_var.set("")
        self.school_var.set("")
        self.grade_var.set(self.settings["default_grade"])
        self.exam_type_var.set(self.settings["default_exam_type"])
        self.term_var.set(self.settings["default_term"])
        self.chinese_text.delete("1.0", tk.END)
        self.hint_text.delete(0, tk.END)
        self.english_text.delete("1.0", tk.END)
        self.update_preview()
    
    def refresh_list(self):
        """刷新列表显示"""
        # 清空现有项目
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 添加数据到列表
        for i, record in enumerate(self.data):
            self.tree.insert("", tk.END, values=(
                i+1,
                record['year'],
                record['region'],
                record['exam_type'],
                record['grade'],
                record['chinese'][:30] + "..." if len(record['chinese']) > 30 else record['chinese'],
                record['hint']
            ))
    
    def delete_selected(self):
        """删除选中的记录"""
        selected_item = self.tree.selection()
        if not selected_item:
            messagebox.showwarning("警告", "请先选择要删除的记录！")
            return
        
        # 获取选中项的序号
        item_values = self.tree.item(selected_item)['values']
        index = int(item_values[0]) - 1  # 转换为0基索引
        
        # 确认删除
        result = messagebox.askyesno("确认", f"确定要删除第 {index+1} 条记录吗？\n内容: {item_values[5][:20]}...")
        if result:
            del self.data[index]
            self.save_data()
            self.refresh_list()
            messagebox.showinfo("成功", "记录已删除！")
    
    def export_to_word(self):
        """导出数据到Word文档"""
        if not self.data:
            messagebox.showwarning("警告", "没有数据可以导出！")
            return
        
        # 按提示词首字母排序
        sorted_data = sorted(self.data, key=lambda x: x['hint'][0].upper() if x['hint'] else '')
        
        # 创建Word文档
        doc = Document()
        
        # 设置全局样式
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'
        font.size = Pt(10.5)
        style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        
        # 设置段落格式
        paragraph_format = style.paragraph_format
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        paragraph_format.space_after = Pt(0)
        paragraph_format.space_before = Pt(0)
        
        # 添加内容
        for i, record in enumerate(sorted_data, start=1):
            # 构建第一行格式: 序号. [索引汇总] 中文(提示词)
            index_summary = f"[{record['year']}{record['region']}高{record['grade'][1:]}{record['exam_type']}]"
            line1 = f"{i}. {index_summary} {record['chinese']}({record['hint']})"
            
            # 添加第一行
            p1 = doc.add_paragraph(line1)
            p1.style = 'Normal'
            
            # 添加第二行：英文译文
            p2 = doc.add_paragraph(record['english'])
            p2.style = 'Normal'
            
            # 添加空行分隔
            doc.add_paragraph('')
        
        # 保存文档
        filename = "etnote_export.docx"
        doc.save(filename)
        messagebox.showinfo("成功", f"数据已导出到 {filename}\n共导出 {len(sorted_data)} 条记录")
    
    def open_settings(self):
        """打开设置窗口"""
        settings_window = ctk.CTkToplevel(self.root)
        settings_window.title("设置")
        settings_window.geometry("400x250")
        settings_window.grab_set()  # 模态窗口
        
        # 默认年级设置
        grade_frame = ctk.CTkFrame(settings_window)
        grade_frame.pack(pady=10, padx=20, fill=tk.X)
        ctk.CTkLabel(grade_frame, text="默认年级:").pack(side=tk.LEFT, padx=10)
        grade_var = ctk.StringVar(value=self.settings["default_grade"])
        grade_options = ["高一", "高二", "高三"]
        ctk.CTkComboBox(grade_frame, values=grade_options, variable=grade_var, width=120).pack(side=tk.RIGHT, padx=10)
        
        # 默认考试类型设置
        exam_frame = ctk.CTkFrame(settings_window)
        exam_frame.pack(pady=10, padx=20, fill=tk.X)
        ctk.CTkLabel(exam_frame, text="默认考试类型:").pack(side=tk.LEFT, padx=10)
        exam_var = ctk.StringVar(value=self.settings["default_exam_type"])
        exam_options = ["月考", "期中", "期末", "一模", "二模"]
        ctk.CTkComboBox(exam_frame, values=exam_options, variable=exam_var, width=120).pack(side=tk.RIGHT, padx=10)
        
        # 默认学期设置
        term_frame = ctk.CTkFrame(settings_window)
        term_frame.pack(pady=10, padx=20, fill=tk.X)
        ctk.CTkLabel(term_frame, text="默认学期:").pack(side=tk.LEFT, padx=10)
        term_var = ctk.StringVar(value=self.settings["default_term"])
        term_options = ["上学期", "下学期"]
        ctk.CTkComboBox(term_frame, values=term_options, variable=term_var, width=120).pack(side=tk.RIGHT, padx=10)
        
        # 保存按钮
        save_frame = ctk.CTkFrame(settings_window)
        save_frame.pack(pady=20, padx=20, fill=tk.X)
        
        def save_settings():
            self.settings["default_grade"] = grade_var.get()
            self.settings["default_exam_type"] = exam_var.get()
            self.settings["default_term"] = term_var.get()
            self.save_settings()
            settings_window.destroy()
            messagebox.showinfo("成功", "设置已保存！")
        
        save_button = ctk.CTkButton(save_frame, text="保存设置", command=save_settings)
        save_button.pack(pady=10)
    
    def on_closing(self):
        """关闭程序时保存数据"""
        self.save_data()
        self.root.destroy()
    
    def run(self):
        """运行程序"""
        self.root.mainloop()

if __name__ == "__main__":
    app = EtNoteApp()
    app.run()
