import os
import sys
import json
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import customtkinter as ctk

# 全局样式初始化
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("dark-blue")
ctk.set_widget_scaling(1.0)
ctk.set_window_scaling(1.0)

class EtNoteApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("EtNote - English Translation Note")
        self.geometry("1150x720")
        self.minsize(950, 600)
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        self.data_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "etnote_data.json")
        self.data = []

        self._init_styles()
        self._build_ui()
        self.load_data()  # ✅ 已修正：原为 self._load_data()

    def _init_styles(self):
        """深度定制 Treeview 以适配深色模式"""
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Custom.Treeview",
                        background="#1e1e1e",
                        foreground="#e0e0e0",
                        fieldbackground="#1e1e1e",
                        borderwidth=0,
                        font=("Microsoft YaHei", 10),
                        rowheight=28)
        style.configure("Custom.Treeview.Heading",
                        background="#161616",
                        foreground="#9a9a9a",
                        font=("Microsoft YaHei", 10, "bold"),
                        borderwidth=0)
        style.map("Custom.Treeview",
                  background=[("selected", "#0d5f9e")],
                  foreground=[("selected", "#ffffff")])

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=2)
        self.grid_columnconfigure(1, weight=3)
        self.grid_rowconfigure(0, weight=1)

        # ================= 左侧录入面板 =================
        left = ctk.CTkScrollableFrame(self, fg_color="#161616", corner_radius=0, scrollbar_button_color="#333")
        left.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")

        ctk.CTkLabel(left, text="📝 录入模块", font=ctk.CTkFont(size=18, weight="bold")).pack(anchor="w", pady=(0, 10), padx=15)

        # 索引区
        idx_f = ctk.CTkFrame(left, fg_color="#222222", corner_radius=12)
        idx_f.pack(fill="x", pady=(0, 10), padx=15)

        self.e_y = self._entry(idx_f, "2024", 0, 0)
        self.e_r = self._entry(idx_f, "浦东区", 0, 1)
        self.e_s = self._entry(idx_f, "XX中学(可选)", 0, 2)
        self.e_g = self._entry(idx_f, "高三", 0, 3)
        
        self.c_exam = ctk.CTkComboBox(idx_f, values=["月考", "期中", "期末", "一模", "二模", "联考"], state="readonly", width=90)
        self.c_exam.set("一模")
        self.c_exam.grid(row=0, column=4, padx=8, pady=10, sticky="w")
        
        self.e_t = self._entry(idx_f, "上学期", 0, 5)

        # 内容区
        cont_f = ctk.CTkFrame(left, fg_color="#222222", corner_radius=12)
        cont_f.pack(fill="both", expand=True, pady=(0, 10), padx=15)

        self.tb_cn = self._tb(cont_f, "中文题干", height=70, row=0)
        self.tb_ht = self._tb(cont_f, "提示词/考点词 (导出排序依据)", height=40, row=1)
        self.tb_en = self._tb(cont_f, "英文译文", height=70, row=2)

        # 预览区
        ctk.CTkLabel(left, text="🔍 格式预览", text_color="#666").pack(anchor="w", padx=15, pady=(10,0))
        self.tb_pv = ctk.CTkTextbox(left, height=48, corner_radius=8, state="disabled", fg_color="#0d0d0d", border_color="#333", border_width=1, font=ctk.CTkFont(family="Consolas", size=11))
        self.tb_pv.pack(fill="x", padx=15, pady=(2,10))

        # 按钮区
        btn_f = ctk.CTkFrame(left, fg_color="transparent")
        btn_f.pack(fill="x", pady=(0, 10), padx=15)
        self.b_add = ctk.CTkButton(btn_f, text="✅ 录入至列表", command=self.add_entry, fg_color="#28a745", hover_color="#1e7e34", height=42, font=ctk.CTkFont(size=13, weight="bold"))
        self.b_add.pack(side="left", padx=(0,8), expand=True, fill="x")
        self.b_clr = ctk.CTkButton(btn_f, text="🧹 清空表单", command=self.clear_form, fg_color="#555", hover_color="#444", height=42)
        self.b_clr.pack(side="left", expand=True, fill="x")

        # ================= 右侧列表面板 =================
        right = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        right.grid(row=0, column=1, padx=(0,12), pady=12, sticky="nsew")
        right.grid_rowconfigure(0, weight=1)
        right.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(right, text="📚 真题列表 (点击选中/按Delete删除)", font=ctk.CTkFont(size=16, weight="bold")).grid(row=0, column=0, columnspan=2, pady=(0,8), sticky="w", padx=15)

        cols = ("idx", "cn", "hint")
        self.tree = ttk.Treeview(right, columns=cols, show="headings", style="Custom.Treeview", height=15)
        self.tree.heading("idx", text="索引汇总", anchor="w")
        self.tree.heading("cn", text="中文题干", anchor="w")
        self.tree.heading("hint", text="提示词", anchor="w")
        self.tree.column("idx", width=150, stretch=False, anchor="w")
        self.tree.column("cn", width=250, stretch=True, anchor="w")
        self.tree.column("hint", width=120, stretch=False, anchor="w")
        self.tree.grid(row=1, column=0, sticky="nsew", padx=15)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())

        vsb = ttk.Scrollbar(right, orient="vertical", command=self.tree.yview, style="Custom.Treeview")
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.grid(row=1, column=1, sticky="ns")

        # 操作按钮
        act_f = ctk.CTkFrame(right, fg_color="transparent")
        act_f.grid(row=2, column=0, columnspan=2, pady=15, padx=15, sticky="ew")
        self.b_del = ctk.CTkButton(act_f, text="❌ 删除选中", command=self.delete_selected, fg_color="#d32f2f", hover_color="#b71c1c", height=38)
        self.b_del.pack(side="left", padx=(0,8), expand=True, fill="x")
        self.b_exp = ctk.CTkButton(act_f, text="💾 导出 Word", command=self.export_word, fg_color="#1976d2", hover_color="#1565c0", height=38, font=ctk.CTkFont(size=13, weight="bold"))
        self.b_exp.pack(side="right", expand=True, fill="x")

        # 绑定输入监听
        for w in [self.e_y, self.e_r, self.e_s, self.e_g, self.e_t, self.c_exam, self.tb_cn, self.tb_ht, self.tb_en]:
            w.bind("<KeyRelease>", lambda e: self.update_preview())
        self.c_exam.bind("<<ComboboxSelected>>", lambda e: self.update_preview())
        self.update_preview()

    def _entry(self, parent, ph, r, c):
        e = ctk.CTkEntry(parent, placeholder_text=ph, height=34, corner_radius=6, border_width=0, fg_color="#2a2a2a")
        e.grid(row=r, column=c, padx=8, pady=10, sticky="w")
        return e

    def _tb(self, parent, ph, height, row):
        lbl = ctk.CTkLabel(parent, text=ph, text_color="#888", anchor="w", font=ctk.CTkFont(size=10))
        lbl.grid(row=row, column=0, padx=12, sticky="nw", pady=(14,0) if row>0 else (10,0))
        tb = ctk.CTkTextbox(parent, height=height, corner_radius=6, font=ctk.CTkFont(family="Microsoft YaHei", size=11), border_width=0)
        tb.grid(row=row, column=0, padx=12, pady=(4 if row==0 else 2, 14), sticky="we")
        return tb

    def update_preview(self):
        idx = "".join([self.e_y.get().strip(), self.e_r.get().strip(), self.e_s.get().strip(),
                       self.e_g.get().strip(), self.c_exam.get().strip(), self.e_t.get().strip()])
        idx = f"[{idx}]" if idx else ""
        cn = self.tb_cn.get("1.0", "end-1c").strip()
        ht = self.tb_ht.get("1.0", "end-1c").strip()
        pv = f"{idx} {cn} ({ht})" if cn and ht else (f"{idx} {cn}" if cn else "等待输入...")
        self.tb_pv.configure(state="normal")
        self.tb_pv.delete("1.0", "end")
        self.tb_pv.insert("1.0", pv)
        self.tb_pv.configure(state="disabled")

    def _get_idx_string(self):
        return "".join(filter(None, [self.e_y.get().strip(), self.e_r.get().strip(), self.e_s.get().strip(),
                                     self.e_g.get().strip(), self.c_exam.get().strip(), self.e_t.get().strip()]))

    def add_entry(self):
        cn = self.tb_cn.get("1.0", "end-1c").strip()
        ht = self.tb_ht.get("1.0", "end-1c").strip()
        en = self.tb_en.get("1.0", "end-1c").strip()
        if not cn:
            messagebox.showwarning("提示", "中文题干不能为空")
            return

        item = {
            "id": int(datetime.now().timestamp() * 1000),
            "idx": self._get_idx_string(),
            "cn": cn, "ht": ht, "en": en,
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M")
        }
        self.data.append(item)
        self.save_data()
        self.refresh_tree()
        self.clear_form()
        messagebox.showinfo("成功", "✅ 已录入")

    def refresh_tree(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        # 倒序显示，最新录入在顶部
        for d in reversed(self.data):
            cn_preview = d["cn"] if len(d["cn"])<=20 else d["cn"][:19]+"…"
            self.tree.insert("", "end", values=(d["idx"], cn_preview, d["ht"]), tags=(str(d["id"]),))

    def get_selected_id(self):
        sel = self.tree.selection()
        if not sel: return None
        tags = self.tree.item(sel[0], "tags")
        return tags[0] if tags else None

    def delete_selected(self):
        target = self.get_selected_id()
        if not target: return
        self.data = [d for d in self.data if str(d["id"]) != target]
        self.save_data()
        self.refresh_tree()

    def clear_form(self):
        for w in [self.e_y, self.e_r, self.e_s, self.e_g, self.e_t]: w.delete(0, "end")
        self.c_exam.set("一模")
        for w in [self.tb_cn, self.tb_ht, self.tb_en]: w.delete("1.0", "end")

    # ================= 持久化 =================
    def load_data(self):
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, "r", encoding="utf-8") as f:
                    self.data = json.load(f)
            except Exception:
                self.data = []
        self.refresh_tree()

    def save_data(self):
        with open(self.data_file, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def on_close(self):
        self.save_data()
        self.destroy()

    # ================= Word 导出 =================
    def export_word(self):
        if not self.data:
            messagebox.showwarning("提示", "列表为空，请先录入真题。")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
            initialfilename=f"EtNote_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
            title="保存导出文档"
        )
        if not path: return

        # 排序逻辑：按提示词首字母 A-Z，空提示词排最后
        def sort_key(item):
            ht = item.get("ht", "").strip().lower()
            return ht or "{zzz"
        
        sorted_data = sorted(self.data, key=sort_key)

        doc = Document()
        style = doc.styles["Normal"]
        style.font.size = Pt(10.5)  # 五号字
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        style.paragraph_format.space_before = Pt(0)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.0

        for i, d in enumerate(sorted_data, 1):
            idx = f"[{d['idx']}]" if d["idx"] else ""
            line1 = f"{i}. {idx} {d['cn']}({d['ht']})"
            line2 = d['en']

            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.0

            # 第一行
            r1 = p.add_run(line1)
            r1.font.size = Pt(10.5)
            r1.font.name = "Times New Roman"
            r1._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

            # 换行
            p.add_run("\n")

            # 第二行
            r2 = p.add_run(line2)
            r2.font.size = Pt(10.5)
            r2.font.name = "Times New Roman"
            r2._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

        doc.save(path)
        messagebox.showinfo("导出成功", f"✅ 已按提示词首字母排序导出。\n路径：{os.path.abspath(path)}\n共 {len(sorted_data)} 条")
        if sys.platform == "win32": os.startfile(path)

if __name__ == "__main__":
    app = EtNoteApp()
    app.mainloop()
