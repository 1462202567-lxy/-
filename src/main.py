import re
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook, load_workbook

STATUS_OPTIONS = ["待处理", "已添加", "未找到", "已存在", "稍后跟进"]


@dataclass
class Customer:
    name: str
    phone_raw: str
    phone_clean: str
    note: str
    status: str = "待处理"
    added_time: str = ""
    fail_reason: str = ""


class WeChatAssistantApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("微信客户半自动添加助手")
        self.root.geometry("1100x650")

        self.customers: list[Customer] = []
        self.current_index = -1
        self.source_file: Path | None = None

        self._build_ui()

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill=tk.X)

        ttk.Button(top, text="导入 Excel", command=self.import_excel).pack(side=tk.LEFT)
        ttk.Button(top, text="保存结果为新 Excel", command=self.export_excel).pack(side=tk.LEFT, padx=8)
        ttk.Button(top, text="下一个客户（复制手机号）", command=self.next_customer).pack(side=tk.LEFT, padx=8)
        ttk.Button(top, text="打开微信搜索提示", command=self.show_wechat_tip).pack(side=tk.LEFT, padx=8)

        self.file_label = ttk.Label(top, text="未导入文件")
        self.file_label.pack(side=tk.RIGHT)

        columns = ("name", "phone", "note", "status", "time", "reason")
        self.tree = ttk.Treeview(self.root, columns=columns, show="headings", height=20)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        headers = {
            "name": "姓名",
            "phone": "手机号",
            "note": "备注",
            "status": "添加状态",
            "time": "添加时间",
            "reason": "失败原因",
        }
        widths = {"name": 120, "phone": 140, "note": 280, "status": 110, "time": 160, "reason": 220}

        for col in columns:
            self.tree.heading(col, text=headers[col])
            self.tree.column(col, width=widths[col], anchor=tk.W)

        action_frame = ttk.Frame(self.root, padding=10)
        action_frame.pack(fill=tk.X)

        ttk.Label(action_frame, text="添加结果：").pack(side=tk.LEFT)
        for s in STATUS_OPTIONS[1:]:
            ttk.Button(action_frame, text=s, command=lambda st=s: self.mark_status(st)).pack(side=tk.LEFT, padx=5)

        self.current_label = ttk.Label(self.root, text="当前客户：无", padding=10)
        self.current_label.pack(fill=tk.X)

    @staticmethod
    def clean_phone(phone: str) -> str:
        value = str(phone or "").strip()
        value = value.replace(" ", "").replace("-", "")
        value = re.sub(r"^\+?86", "", value)
        value = re.sub(r"\D", "", value)
        return value

    def import_excel(self):
        file_path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xltx *.xltm")],
        )
        if not file_path:
            return

        try:
            wb = load_workbook(file_path)
            ws = wb.active
        except Exception as exc:
            messagebox.showerror("读取失败", f"无法读取 Excel 文件：{exc}")
            return

        header_row = [str(c.value).strip() if c.value else "" for c in ws[1]]
        header_map = {name: idx for idx, name in enumerate(header_row)}

        required = ["手机号", "姓名", "备注"]
        missing = [x for x in required if x not in header_map]
        if missing:
            messagebox.showerror("列缺失", f"缺少必要列：{', '.join(missing)}")
            return

        self.customers.clear()
        for row in ws.iter_rows(min_row=2, values_only=True):
            phone_raw = row[header_map["手机号"]] if len(row) > header_map["手机号"] else ""
            name = row[header_map["姓名"]] if len(row) > header_map["姓名"] else ""
            note = row[header_map["备注"]] if len(row) > header_map["备注"] else ""

            if not any([phone_raw, name, note]):
                continue

            self.customers.append(
                Customer(
                    name=str(name or ""),
                    phone_raw=str(phone_raw or ""),
                    phone_clean=self.clean_phone(str(phone_raw or "")),
                    note=str(note or ""),
                )
            )

        self.source_file = Path(file_path)
        self.file_label.config(text=f"已导入：{self.source_file.name}（{len(self.customers)} 条）")
        self.current_index = -1
        self.refresh_table()
        messagebox.showinfo("导入成功", f"已导入 {len(self.customers)} 条客户数据")

    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        for idx, c in enumerate(self.customers):
            self.tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(c.name, c.phone_clean, c.note, c.status, c.added_time, c.fail_reason),
            )

        self.update_current_label()

    def update_current_label(self):
        if 0 <= self.current_index < len(self.customers):
            c = self.customers[self.current_index]
            self.current_label.config(text=f"当前客户：#{self.current_index + 1} {c.name} / {c.phone_clean}")
            self.tree.selection_set(str(self.current_index))
            self.tree.focus(str(self.current_index))
            self.tree.see(str(self.current_index))
        else:
            self.current_label.config(text="当前客户：无")

    def next_customer(self):
        if not self.customers:
            messagebox.showwarning("无数据", "请先导入 Excel")
            return

        next_idx = self.current_index + 1
        while next_idx < len(self.customers) and self.customers[next_idx].status != "待处理":
            next_idx += 1

        if next_idx >= len(self.customers):
            messagebox.showinfo("完成", "所有客户都已处理")
            return

        self.current_index = next_idx
        customer = self.customers[self.current_index]

        self.root.clipboard_clear()
        self.root.clipboard_append(customer.phone_clean)
        self.root.update()

        self.update_current_label()
        messagebox.showinfo("已复制", f"手机号已复制到剪贴板：{customer.phone_clean}")

    def show_wechat_tip(self):
        tip = (
            "请手动打开微信并执行以下步骤：\n"
            "1) 进入添加朋友页面\n"
            "2) 粘贴刚复制的手机号进行搜索\n"
            "3) 人工确认身份后再决定是否添加\n\n"
            "注意：本工具不做自动批量添加，仅提供半自动辅助，降低风控风险。"
        )
        messagebox.showinfo("微信搜索提示", tip)

    def mark_status(self, status: str):
        if not (0 <= self.current_index < len(self.customers)):
            messagebox.showwarning("未选择客户", "请先点击“下一个客户”")
            return

        customer = self.customers[self.current_index]
        customer.status = status
        customer.added_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        customer.fail_reason = "" if status == "已添加" else status

        self.refresh_table()
        self.next_customer()

    def export_excel(self):
        if not self.customers:
            messagebox.showwarning("无数据", "没有可导出的数据")
            return

        default_name = "客户添加结果.xlsx"
        if self.source_file:
            default_name = f"{self.source_file.stem}_结果.xlsx"

        save_path = filedialog.asksaveasfilename(
            title="保存结果文件",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "结果"
        ws.append(["姓名", "手机号(原始)", "手机号(清洗后)", "备注", "添加状态", "添加时间", "失败原因"])

        for c in self.customers:
            ws.append([c.name, c.phone_raw, c.phone_clean, c.note, c.status, c.added_time, c.fail_reason])

        wb.save(save_path)
        messagebox.showinfo("导出成功", f"结果已保存到：{save_path}")


def main() -> None:
    """Application entry point for direct execution."""
    root = tk.Tk()
    root.deiconify()
    WeChatAssistantApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
