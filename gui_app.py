"""合同批量生成器 — 桌面应用程序（tkinter GUI）— 清新绿色主题。"""

import sys
import os
import threading
import traceback
from pathlib import Path
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, font as tkfont

from .config import GeneratorConfig
from .generator import ContractGenerator

# ── 配色方案 ──────────────────────────────────────────────────
COLORS = {
    "bg":            "#F5F9F6",   # 整体背景（淡绿灰）
    "card":          "#FFFFFF",   # 卡片背景
    "primary":       "#2EAC68",   # 主按钮绿
    "primary_hover": "#258F56",   # 主按钮 hover
    "accent":        "#27AE60",   # 强调绿
    "border":        "#D4E8DC",   # 边框
    "text":          "#2C3E50",   # 主文字
    "text_secondary":"#7F8C8D",   # 次要文字
    "log_bg":        "#F0F5F1",   # 日志背景
    "header_bg":     "#2EAC68",   # 头部背景
    "header_fg":     "#FFFFFF",   # 头部文字
    "warning":       "#E67E22",   # 警告色
    "danger":        "#E74C3C",   # 错误色
    "success":       "#27AE60",   # 成功色
}


def _apply_theme(root: tk.Tk):
    """自定义 ttk 样式 — 清新绿色主题。"""
    style = ttk.Style(root)
    style.theme_use("clam")

    # 全局默认字体
    default_font = ("Microsoft YaHei UI", 10)

    # ── 通用配置 ──
    style.configure(".", font=default_font, background=COLORS["bg"],
                    foreground=COLORS["text"], borderwidth=0)

    # ── TFrame ──
    style.configure("TFrame", background=COLORS["bg"])
    style.configure("Card.TFrame", background=COLORS["card"],
                    relief="solid", borderwidth=1)

    # ── TLabel ──
    style.configure("TLabel", background=COLORS["bg"], foreground=COLORS["text"])
    style.configure("Card.TLabel", background=COLORS["card"])
    style.configure("Header.TLabel", background=COLORS["header_bg"],
                    foreground=COLORS["header_fg"], font=("Microsoft YaHei UI", 13, "bold"))
    style.configure("Section.TLabel", font=("Microsoft YaHei UI", 10, "bold"),
                    foreground=COLORS["accent"], background=COLORS["bg"])
    style.configure("Hint.TLabel", foreground=COLORS["text_secondary"],
                    font=("Microsoft YaHei UI", 9), background=COLORS["bg"])
    style.configure("CardHint.TLabel", foreground=COLORS["text_secondary"],
                    font=("Microsoft YaHei UI", 9), background=COLORS["card"])

    # ── TEntry ──
    style.configure("TEntry", fieldbackground=COLORS["card"],
                    borderwidth=1, relief="solid", padding=6)
    style.map("TEntry", bordercolor=[("focus", COLORS["accent"])])

    # ── TButton ──
    style.configure("TButton", padding=(14, 6), borderwidth=1,
                    relief="solid", background=COLORS["card"])
    style.configure("Primary.TButton", background=COLORS["primary"],
                    foreground="#FFFFFF", borderwidth=0, padding=(18, 8),
                    font=("Microsoft YaHei UI", 10, "bold"))
    style.map("Primary.TButton",
              background=[("active", COLORS["primary_hover"]),
                         ("disabled", "#BDC3C7")],
              foreground=[("disabled", "#FFFFFF")])
    style.configure("Secondary.TButton", padding=(14, 6))
    style.configure("Browse.TButton", padding=(8, 6))

    # ── TLabelFrame ──
    style.configure("TLabelframe", background=COLORS["bg"],
                    bordercolor=COLORS["border"], relief="solid",
                    borderwidth=1, padding=12)
    style.configure("TLabelframe.Label", background=COLORS["bg"],
                    foreground=COLORS["accent"],
                    font=("Microsoft YaHei UI", 10, "bold"))

    # ── TCheckbutton ──
    style.configure("TCheckbutton", background=COLORS["bg"])

    # ── TCombobox ──
    style.configure("TCombobox", padding=4)

    # ── TProgressbar ──
    style.configure("TProgressbar", troughcolor=COLORS["border"],
                    background=COLORS["accent"], thickness=6)

    # ── TSeparator ──
    style.configure("TSeparator", background=COLORS["border"])


class ContractGeneratorGUI:
    """合同批量生成器桌面界面。"""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("合同批量生成器")
        self.root.geometry("720x720")
        self.root.minsize(620, 600)
        self.root.configure(bg=COLORS["bg"])

        _apply_theme(root)

        # 默认输出目录
        self.default_output = str(Path.cwd() / "output")

        # ── 变量绑定 ──
        self.var_template = tk.StringVar()
        self.var_data = tk.StringVar()
        self.var_sheet = tk.StringVar(value="")
        self.var_output = tk.StringVar(value=self.default_output)
        self.var_naming = tk.StringVar(value="{供应商名称}_{合同编号}")
        self.var_image_mode = tk.StringVar(value="auto")
        self.var_strict = tk.BooleanVar(value=False)
        self.var_detail_sheet = tk.StringVar(value="供货清单")
        self.var_detail_match = tk.StringVar(value="供应商名称")
        self.var_detail_marker = tk.StringVar(value="明细行")

        self._build_ui()
        self._center_window()

    # ── UI 构建 ──────────────────────────────────────────────

    def _build_ui(self):
        """构建全部界面。"""
        # ── 头部标题栏 ──
        header = tk.Frame(self.root, bg=COLORS["header_bg"], height=56)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        tk.Label(header, text="  📋  合同批量生成器", bg=COLORS["header_bg"],
                 fg=COLORS["header_fg"], font=("Microsoft YaHei UI", 13, "bold"),
                 anchor="w").pack(side=tk.LEFT, padx=18, pady=12)

        tk.Label(header, text="Word 模板 + Excel 数据 → 批量合同 ",
                 bg=COLORS["header_bg"], fg="#C8F0D8",
                 font=("Microsoft YaHei UI", 9)).pack(side=tk.RIGHT, padx=18, pady=14)

        # ── 可滚动主区域 ──
        main_canvas = tk.Canvas(self.root, bg=COLORS["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.root, orient=tk.VERTICAL, command=main_canvas.yview)
        self._main_frame = ttk.Frame(main_canvas, padding=16)

        self._main_frame.bind("<Configure>",
            lambda e: main_canvas.configure(scrollregion=main_canvas.bbox("all")))

        main_canvas.create_window((0, 0), window=self._main_frame, anchor="nw",
                                  tags="self._main_frame")
        main_canvas.configure(yscrollcommand=scrollbar.set)

        # 鼠标滚轮支持
        def _on_mousewheel(event):
            main_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        main_canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # 让 canvas 宽度跟随窗口
        def _conf_canvas(event):
            main_canvas.itemconfig("self._main_frame", width=event.width)
        main_canvas.bind("<Configure>", _conf_canvas)

        main_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        # 仅在需要时显示滚动条
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        main = self._main_frame

        # ── 1. 数据源（卡片） ──
        self._mk_section_label(main, "📁  数据源")
        card = ttk.Frame(main, style="Card.TFrame", padding=14)
        card.pack(fill=tk.X, pady=(2, 10))

        self._mk_file_row(card, "Word 模板", self.var_template,
                          "选择 .docx 模板文件",
                          [("Word 文档", "*.docx"), ("所有文件", "*.*")])
        self._mk_file_row(card, "Excel 数据", self.var_data,
                          "选择 .xlsx 数据文件",
                          [("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")])
        self._mk_file_row(card, "输出目录", self.var_output,
                          "选择合同输出目录", None, directory=True)

        # 工作表 + 图片模式 + 文件命名
        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill=tk.X, pady=(4, 2))
        ttk.Label(row, text="工作表", style="Card.TLabel",
                  width=9, anchor="e").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(row, textvariable=self.var_sheet, width=16).pack(side=tk.LEFT)
        ttk.Label(row, text="  (留空默认首张表)", style="CardHint.TLabel").pack(side=tk.LEFT)

        ttk.Label(row, text="图片模式", style="Card.TLabel",
                  anchor="e").pack(side=tk.LEFT, padx=(24, 6))
        cmb = ttk.Combobox(row, textvariable=self.var_image_mode,
                           values=["auto", "path", "embedded"],
                           state="readonly", width=10)
        cmb.pack(side=tk.LEFT)

        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill=tk.X, pady=(6, 0))
        ttk.Label(row, text="文件命名", style="Card.TLabel",
                  width=9, anchor="e").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(row, textvariable=self.var_naming).pack(side=tk.LEFT,
            fill=tk.X, expand=True)
        ttk.Label(row, text="  如 {供应商名称}_{合同编号}",
                  style="CardHint.TLabel").pack(side=tk.LEFT)

        # ── 2. 供货清单配置 ──
        self._mk_section_label(main, "📦  供货清单（明细表）配置")
        card = ttk.Frame(main, style="Card.TFrame", padding=14)
        card.pack(fill=tk.X, pady=(2, 10))

        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill=tk.X)
        ttk.Label(row, text="Sheet 名", style="Card.TLabel",
                  width=9, anchor="e").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(row, textvariable=self.var_detail_sheet, width=18).pack(side=tk.LEFT)

        ttk.Label(row, text="匹配列", style="Card.TLabel",
                  anchor="e").pack(side=tk.LEFT, padx=(24, 6))
        ttk.Entry(row, textvariable=self.var_detail_match, width=14).pack(side=tk.LEFT)
        ttk.Label(row, text="  (与主表关联的列名)",
                  style="CardHint.TLabel").pack(side=tk.LEFT)

        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(row, text="标记前缀", style="Card.TLabel",
                  width=9, anchor="e").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(row, textvariable=self.var_detail_marker, width=18).pack(side=tk.LEFT)
        ttk.Label(row, text="  (模板中占位符前缀，如 明细行_产品名称)",
                  style="CardHint.TLabel").pack(side=tk.LEFT)

        # ── 3. 选项 ──
        self._mk_section_label(main, "⚙️  选项")
        card = ttk.Frame(main, style="Card.TFrame", padding=14)
        card.pack(fill=tk.X, pady=(2, 10))

        ttk.Checkbutton(card, text="严格模式 — Excel 中多余的列若模板无对应占位符则报警",
                        variable=self.var_strict).pack(anchor="w")

        # ── 4. 操作按钮 ──
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=(6, 10))

        self.btn_generate = ttk.Button(btn_frame, text="  ▶  开始生成合同",
                                       style="Primary.TButton",
                                       command=self._start_generation)
        self.btn_generate.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_dry = ttk.Button(btn_frame, text="  🔍  预演检查",
                                  style="Secondary.TButton",
                                  command=self._start_dry_run)
        self.btn_dry.pack(side=tk.LEFT)

        self.progress = ttk.Progressbar(btn_frame, mode="indeterminate", length=140)
        self.progress.pack(side=tk.RIGHT, padx=(0, 4))
        self.progress_label = ttk.Label(btn_frame, text="",
                                        style="Hint.TLabel")
        self.progress_label.pack(side=tk.RIGHT, padx=(0, 8))

        # ── 5. 日志区域 ──
        self._mk_section_label(main, "📝  输出日志")
        log_frame = tk.Frame(main, bg=COLORS["border"], padx=1, pady=1)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log = scrolledtext.ScrolledText(
            log_frame,
            font=("Consolas", 10),
            bg=COLORS["log_bg"],
            fg=COLORS["text"],
            insertbackground=COLORS["accent"],
            selectbackground=COLORS["accent"],
            selectforeground="#FFFFFF",
            relief=tk.FLAT,
            borderwidth=0,
            padx=10,
            pady=8,
            wrap=tk.WORD,
            state=tk.DISABLED,
        )
        self.log.pack(fill=tk.BOTH, expand=True)

        # 日志颜色 tag
        self.log.tag_config("ok", foreground=COLORS["success"])
        self.log.tag_config("fail", foreground=COLORS["danger"])
        self.log.tag_config("warn", foreground=COLORS["warning"])
        self.log.tag_config("info", foreground=COLORS["text_secondary"])
        self.log.tag_config("header", foreground=COLORS["accent"],
                            font=("Consolas", 10, "bold"))

    # ── 辅助构建方法 ───────────────────────────────────────

    def _mk_section_label(self, parent, text):
        """画一个绿色小标题。"""
        ttk.Label(parent, text=text, style="Section.TLabel").pack(
            anchor="w", pady=(10, 2))

    def _mk_file_row(self, parent, label_text, var, title_hint, filetypes,
                     directory=False):
        """一个文件/目录选择行。"""
        row = ttk.Frame(parent, style="Card.TFrame")
        row.pack(fill=tk.X, pady=3)
        ttk.Label(row, text=label_text, style="Card.TLabel",
                  width=9, anchor="e").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(row, textvariable=var).pack(side=tk.LEFT,
            fill=tk.X, expand=True, padx=(0, 4))

        if directory:
            cmd = lambda: self._browse_dir(var, title_hint)
        else:
            cmd = lambda: self._browse_file(var, title_hint, filetypes)
        ttk.Button(row, text="浏览...", style="Browse.TButton",
                   command=cmd).pack(side=tk.RIGHT)

    # ── 文件浏览 ────────────────────────────────────────────

    def _browse_file(self, var, title, filetypes):
        path = filedialog.askopenfilename(title=title, filetypes=filetypes)
        if path:
            var.set(path)

    def _browse_dir(self, var, title):
        path = filedialog.askdirectory(title=title)
        if path:
            var.set(path)

    # ── 构建配置 ────────────────────────────────────────────

    def _build_config(self) -> GeneratorConfig:
        return GeneratorConfig(
            template_path=self.var_template.get().strip(),
            data_path=self.var_data.get().strip(),
            sheet_name=self.var_sheet.get().strip() or None,
            output_dir=self.var_output.get().strip() or "output/",
            output_naming=self.var_naming.get().strip() or "{供应商名称}_{合同编号}",
            image_mode=self.var_image_mode.get(),
            strict_placeholders=self.var_strict.get(),
            skip_invalid_rows=True,
            detail_sheet=self.var_detail_sheet.get().strip(),
            detail_match_column=self.var_detail_match.get().strip(),
            detail_marker=self.var_detail_marker.get().strip(),
        )

    # ── 执行逻辑 ────────────────────────────────────────────

    def _start_generation(self):
        config = self._build_config()
        if not config.template_path:
            messagebox.showwarning("提示", "请先选择 Word 模板文件")
            return
        if not config.data_path:
            messagebox.showwarning("提示", "请先选择 Excel 数据文件")
            return
        self._set_running(True, "正在生成合同...")
        thread = threading.Thread(target=self._do_generate, args=(config,), daemon=True)
        thread.start()

    def _start_dry_run(self):
        config = self._build_config()
        if not config.template_path:
            messagebox.showwarning("提示", "请先选择 Word 模板文件")
            return
        if not config.data_path:
            messagebox.showwarning("提示", "请先选择 Excel 数据文件")
            return
        self._set_running(True, "正在预演检查...")
        thread = threading.Thread(target=self._do_dry_run, args=(config,), daemon=True)
        thread.start()

    def _do_generate(self, config: GeneratorConfig):
        try:
            self._log("header", f"══════ 开始生成  {datetime.now():%Y-%m-%d %H:%M:%S}  ══════")
            self._log("info", f"模板: {config.template_path}")
            self._log("info", f"数据: {config.data_path}")
            self._log("info", f"输出: {config.output_dir}")
            self._log("info", f"图片模式: {config.image_mode}")
            self._log("info", "")

            generator = ContractGenerator(config)
            results = generator.run()

            ok_list = [r for r in results if r["status"] == "ok"]
            err_list = [r for r in results if r["status"] == "error"]

            for r in ok_list:
                self._log("ok", f"  [OK]  第 {r['row']} 行  →  {r['path']}")

            for r in err_list:
                self._log("fail", f"  [失败]  第 {r['row']} 行: {r['error']}")

            self._log("info", "")
            self._log("header",
                f"完成: 成功 {len(ok_list)} 个, 失败 {len(err_list)} 个")
            self._log("header", "══════════════════════════════════════════")

            self.root.after(0, lambda: messagebox.showinfo(
                "完成", f"成功生成 {len(ok_list)} 个合同文件\n失败 {len(err_list)} 个"
            ))
        except Exception as e:
            self._log("fail", f"错误: {e}")
            traceback.print_exc()
            self.root.after(0, lambda: messagebox.showerror("错误", str(e)))
        finally:
            self.root.after(0, lambda: self._set_running(False))

    def _do_dry_run(self, config: GeneratorConfig):
        try:
            self._log("header", f"══════ 预演检查  {datetime.now():%Y-%m-%d %H:%M:%S}  ══════")
            self._log("info", f"模板: {config.template_path}")
            self._log("info", f"数据: {config.data_path}")
            self._log("info", "")

            generator = ContractGenerator(config)
            results = generator.dry_run()

            ok_count = 0
            warn_count = 0
            for r in results:
                if r["status"] == "ok":
                    self._log("ok", f"  [OK]   第 {r['row']} 行  →  {r['file']}")
                    ok_count += 1
                else:
                    self._log("warn", f"  [WARN]  第 {r['row']} 行  →  {r['file']}")
                    warn_count += 1
                for issue in r.get("issues", []):
                    self._log("warn", f"           {issue}")

            self._log("info", "")
            self._log("header",
                f"共 {len(results)} 行: {ok_count} 正常, {warn_count} 有警告")
            self._log("header", "══════════════════════════════════════════")

            self.root.after(0, lambda: messagebox.showinfo(
                "预演完成",
                f"共 {len(results)} 行数据\n{ok_count} 正常, {warn_count} 有警告"
            ))
        except Exception as e:
            self._log("fail", f"错误: {e}")
            traceback.print_exc()
            self.root.after(0, lambda: messagebox.showerror("错误", str(e)))
        finally:
            self.root.after(0, lambda: self._set_running(False))

    def _set_running(self, running: bool, msg: str = ""):
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_generate.config(state=state)
        self.btn_dry.config(state=state)
        if running:
            self.progress.start()
            self.progress_label.config(text=msg)
        else:
            self.progress.stop()
            self.progress_label.config(text="")

    def _log(self, tag: str, text: str):
        def _append():
            self.log.config(state=tk.NORMAL)
            self.log.insert(tk.END, text + "\n", tag)
            self.log.see(tk.END)
            self.log.config(state=tk.DISABLED)
        self.root.after(0, _append)

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"+{x}+{y}")


def main():
    root = tk.Tk()
    ContractGeneratorGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
