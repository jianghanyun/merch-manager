# -*- coding: utf-8 -*-
"""周边商品管理器 - 桌面应用"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import os
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "merch.db")


# ── 数据库层 ──────────────────────────────────────────────────

def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_conn()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS merchandise (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            ip TEXT NOT NULL,
            role TEXT NOT NULL,
            purchase_price REAL NOT NULL DEFAULT 0,
            selling_price REAL NOT NULL DEFAULT 0,
            quantity INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        )
    """)
    conn.commit()
    conn.close()


def insert_item(name, ip, role, purchase_price, selling_price, quantity):
    conn = get_conn()
    conn.execute(
        "INSERT INTO merchandise (name, ip, role, purchase_price, selling_price, quantity, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (name, ip, role, purchase_price, selling_price, quantity, datetime.now().strftime("%Y-%m-%d %H:%M")),
    )
    conn.commit()
    conn.close()


def update_item(item_id, name, ip, role, purchase_price, selling_price, quantity):
    conn = get_conn()
    conn.execute(
        "UPDATE merchandise SET name=?, ip=?, role=?, purchase_price=?, selling_price=?, quantity=? WHERE id=?",
        (name, ip, role, purchase_price, selling_price, quantity, item_id),
    )
    conn.commit()
    conn.close()


def delete_item(item_id):
    conn = get_conn()
    conn.execute("DELETE FROM merchandise WHERE id=?", (item_id,))
    conn.commit()
    conn.close()


def query_items(ip_filter=None, role_filter=None):
    conn = get_conn()
    sql = "SELECT * FROM merchandise WHERE 1=1"
    params = []
    if ip_filter:
        sql += " AND ip=?"
        params.append(ip_filter)
    if role_filter:
        sql += " AND role=?"
        params.append(role_filter)
    sql += " ORDER BY id DESC"
    rows = conn.execute(sql, params).fetchall()
    conn.close()
    return rows


def get_distinct_ips():
    conn = get_conn()
    rows = conn.execute("SELECT DISTINCT ip FROM merchandise ORDER BY ip").fetchall()
    conn.close()
    return [r["ip"] for r in rows]


def get_distinct_roles():
    conn = get_conn()
    rows = conn.execute("SELECT DISTINCT role FROM merchandise ORDER BY role").fetchall()
    conn.close()
    return [r["role"] for r in rows]


# ── 编辑弹窗 ──────────────────────────────────────────────────

class EditDialog(tk.Toplevel):
    """添加/编辑商品的弹窗"""

    def __init__(self, parent, title="添加商品", data=None):
        super().__init__(parent)
        self.title(title)
        self.geometry("420x360")
        self.resizable(False, False)
        self.result = None

        # 居中
        self.transient(parent)
        self.grab_set()
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - 420) // 2
        y = parent.winfo_y() + (parent.winfo_height() - 360) // 2
        self.geometry(f"+{x}+{y}")

        fields = ["名称", "IP", "角色", "购入价格", "卖出价格", "数量"]
        self.entries = {}

        frame = ttk.Frame(self, padding=20)
        frame.pack(fill="both", expand=True)

        for i, label in enumerate(fields):
            ttk.Label(frame, text=label + "：").grid(row=i, column=0, sticky="e", pady=6, padx=(0, 10))
            entry = ttk.Entry(frame, width=30)
            entry.grid(row=i, column=1, pady=6)
            self.entries[label] = entry

        # 填充已有数据
        if data:
            self.entries["名称"].insert(0, data.get("name", ""))
            self.entries["IP"].insert(0, data.get("ip", ""))
            self.entries["角色"].insert(0, data.get("role", ""))
            self.entries["购入价格"].insert(0, data.get("purchase_price", ""))
            self.entries["卖出价格"].insert(0, data.get("selling_price", ""))
            self.entries["数量"].insert(0, data.get("quantity", ""))

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=len(fields), column=0, columnspan=2, pady=(20, 0))
        ttk.Button(btn_frame, text="确定", command=self._on_ok).pack(side="left", padx=10)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side="left", padx=10)

        self.wait_window(self)

    def _on_ok(self):
        name = self.entries["名称"].get().strip()
        ip = self.entries["IP"].get().strip()
        role = self.entries["角色"].get().strip()
        pp_str = self.entries["购入价格"].get().strip()
        sp_str = self.entries["卖出价格"].get().strip()
        q_str = self.entries["数量"].get().strip()

        if not name or not ip or not role:
            messagebox.showwarning("提示", "名称、IP、角色不能为空", parent=self)
            return
        try:
            pp = float(pp_str) if pp_str else 0.0
            sp = float(sp_str) if sp_str else 0.0
        except ValueError:
            messagebox.showwarning("提示", "价格必须为数字", parent=self)
            return
        try:
            q = int(q_str) if q_str else 0
        except ValueError:
            messagebox.showwarning("提示", "数量必须为整数", parent=self)
            return

        self.result = {
            "name": name, "ip": ip, "role": role,
            "purchase_price": pp, "selling_price": sp, "quantity": q,
        }
        self.destroy()


# ── 主界面 ──────────────────────────────────────────────────

class MerchApp:
    COLUMNS = ("id", "name", "ip", "role", "purchase_price", "selling_price", "quantity", "created_at")
    HEADINGS = ("ID", "名称", "IP", "角色", "购入价格", "卖出价格", "数量", "创建时间")
    WIDTHS = (50, 150, 120, 120, 90, 90, 60, 130)

    def __init__(self, root):
        self.root = root
        self.root.title("周边商品管理器")
        self.root.geometry("1050x650")
        self.root.minsize(900, 500)

        # 尝试居中
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w, h = 1050, 650
        self.root.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

        self._build_ui()
        self.refresh_data()

    # ── UI 构建 ──

    def _build_ui(self):
        # 筛选区
        filter_frame = ttk.LabelFrame(self.root, text="筛选", padding=10)
        filter_frame.pack(fill="x", padx=10, pady=(10, 5))

        ttk.Label(filter_frame, text="IP：").pack(side="left")
        self.ip_var = tk.StringVar()
        self.ip_combo = ttk.Combobox(filter_frame, textvariable=self.ip_var, width=18, state="readonly")
        self.ip_combo.pack(side="left", padx=(0, 15))

        ttk.Label(filter_frame, text="角色：").pack(side="left")
        self.role_var = tk.StringVar()
        self.role_combo = ttk.Combobox(filter_frame, textvariable=self.role_var, width=18, state="readonly")
        self.role_combo.pack(side="left", padx=(0, 15))

        ttk.Button(filter_frame, text="筛选", command=self.refresh_data).pack(side="left", padx=5)
        ttk.Button(filter_frame, text="重置", command=self._reset_filter).pack(side="left", padx=5)

        # 表格
        tree_frame = ttk.Frame(self.root)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=5)

        self.tree = ttk.Treeview(tree_frame, columns=self.COLUMNS, show="headings", selectmode="browse")
        for col, heading, width in zip(self.COLUMNS, self.HEADINGS, self.WIDTHS):
            self.tree.heading(col, text=heading)
            anchor = "e" if col in ("purchase_price", "selling_price", "quantity") else "w"
            self.tree.column(col, width=width, anchor=anchor)

        scrollbar_y = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        # 双击编辑
        self.tree.bind("<Double-1>", self._on_edit)

        # 按钮区
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill="x", padx=10, pady=5)

        ttk.Button(btn_frame, text="➕ 添加", command=self._on_add).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="✏️ 编辑", command=self._on_edit).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="🗑️ 删除", command=self._on_delete).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="📥 导出 Excel", command=self._on_export).pack(side="left", padx=5)

        # 统计栏
        self.stat_var = tk.StringVar(value="")
        stat_bar = ttk.Label(self.root, textvariable=self.stat_var, relief="sunken", anchor="w", padding=(10, 4))
        stat_bar.pack(fill="x", padx=10, pady=(0, 10))

    # ── 数据操作 ──

    def refresh_data(self):
        """刷新表格和筛选下拉"""
        ip = self.ip_var.get() if self.ip_var.get() != "全部" else None
        role = self.role_var.get() if self.role_var.get() != "全部" else None

        rows = query_items(ip_filter=ip, role_filter=role)

        # 清空表格
        for item in self.tree.get_children():
            self.tree.delete(item)

        total_qty = 0
        total_cost = 0.0
        total_value = 0.0

        for r in rows:
            self.tree.insert("", "end", values=(
                r["id"], r["name"], r["ip"], r["role"],
                f'{r["purchase_price"]:.2f}', f'{r["selling_price"]:.2f}',
                r["quantity"], r["created_at"],
            ))
            total_qty += r["quantity"]
            total_cost += r["purchase_price"] * r["quantity"]
            total_value += r["selling_price"] * r["quantity"]

        profit = total_value - total_cost
        self.stat_var.set(
            f"共 {len(rows)} 条记录  |  总数量: {total_qty}  |  "
            f"总购入成本: ¥{total_cost:,.2f}  |  总卖出估值: ¥{total_value:,.2f}  |  "
            f"预期利润: ¥{profit:,.2f}"
        )

        # 更新下拉
        ips = ["全部"] + get_distinct_ips()
        roles = ["全部"] + get_distinct_roles()
        self.ip_combo["values"] = ips
        self.role_combo["values"] = roles
        if self.ip_var.get() not in ips:
            self.ip_var.set("全部")
        if self.role_var.get() not in roles:
            self.role_var.set("全部")

    def _reset_filter(self):
        self.ip_var.set("全部")
        self.role_var.set("全部")
        self.refresh_data()

    def _on_add(self):
        dlg = EditDialog(self.root, title="添加商品")
        if dlg.result:
            r = dlg.result
            insert_item(r["name"], r["ip"], r["role"], r["purchase_price"], r["selling_price"], r["quantity"])
            self.refresh_data()

    def _on_edit(self, event=None):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选择一条记录")
            return
        values = self.tree.item(sel[0], "values")
        data = {
            "name": values[1], "ip": values[2], "role": values[3],
            "purchase_price": values[4], "selling_price": values[5], "quantity": values[6],
        }
        dlg = EditDialog(self.root, title="编辑商品", data=data)
        if dlg.result:
            r = dlg.result
            update_item(values[0], r["name"], r["ip"], r["role"], r["purchase_price"], r["selling_price"], r["quantity"])
            self.refresh_data()

    def _on_delete(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选择一条记录")
            return
        values = self.tree.item(sel[0], "values")
        name = values[1]
        if messagebox.askyesno("确认删除", f"确定要删除「{name}」吗？"):
            delete_item(values[0])
            self.refresh_data()

    def _on_export(self):
        """导出当前表格数据到 Excel"""
        items = self.tree.get_children()
        if not items:
            messagebox.showinfo("提示", "没有数据可导出")
            return

        filepath = filedialog.asksaveasfilename(
            title="导出 Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialfile=f"周边商品_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        )
        if not filepath:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "周边商品"

        # 表头样式
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_align = Alignment(horizontal="center", vertical="center")
        thin_border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin"),
        )

        # 写表头
        for col_idx, heading in enumerate(self.HEADINGS, 1):
            cell = ws.cell(row=1, column=col_idx, value=heading)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = thin_border

        # 写数据
        for row_idx, item_id in enumerate(items, 2):
            values = self.tree.item(item_id, "values")
            for col_idx, val in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                # 数字列转为数值
                if col_idx in (1, 7):  # id, quantity
                    cell.value = int(val)
                elif col_idx in (5, 6):  # prices
                    cell.value = float(val)
                else:
                    cell.value = val
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border

        # 自动列宽
        col_widths = [6, 22, 18, 18, 12, 12, 8, 18]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[chr(64 + i)].width = w

        wb.save(filepath)
        messagebox.showinfo("导出成功", f"已导出到:\n{filepath}")


# ── 启动 ──────────────────────────────────────────────────

def main():
    init_db()
    root = tk.Tk()
    app = MerchApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
