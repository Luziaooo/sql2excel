import sqlite3
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from tempfile import NamedTemporaryFile
from contextlib import closing
from concurrent.futures import ThreadPoolExecutor
from datetime import date, time
from decimal import Decimal

import sqlglot
from sqlglot import exp
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def connect(kind, database, host, port, user, password):
    if kind == 'sqlite':
        uri = ':memory:' if database == ':memory:' else Path(database).resolve().as_uri() + '?mode=ro'
        db = sqlite3.connect(uri, uri=True)
        db.execute('PRAGMA query_only=ON')
        return db
    options = dict(host=host, user=user, password=password, connect_timeout=10)
    if kind == 'mysql':
        import pymysql
        return pymysql.connect(**options, database=database, port=int(port or 3306),
                               cursorclass=pymysql.cursors.SSCursor)
    import psycopg
    return psycopg.connect(**options, dbname=database, port=int(port or 5432))


def cell(sheet, value, header=False):
    if isinstance(value, bytes):
        value = value.hex()
    elif isinstance(value, (time, date)) and getattr(value, 'tzinfo', None):
        value = value.isoformat()
    elif isinstance(value, int) and abs(value) >= 10**15:
        value = str(value)
    elif isinstance(value, Decimal) and len(value.as_tuple().digits) > 15:
        value = str(value)
    elif value is not None and not isinstance(value, (str, int, float, Decimal, date, time)):
        value = str(value)
    if isinstance(value, str) and len(value) > 32767:
        raise ValueError('单元格超过 Excel 的 32767 字符限制，请调整查询。')
    item = WriteOnlyCell(sheet, value=value)
    if isinstance(value, str):
        item.data_type = 's'
    if header:
        item.font = Font(bold=True, color='FFFFFF')
        item.fill = PatternFill('solid', fgColor='175675')
    return item


def export(cursor, names, target):
    if len(names) > 16384:
        raise ValueError('列数超过 Excel 限制')
    book = Workbook(write_only=True)
    count = 0
    def new_sheet():
        sheet = book.create_sheet(f'查询结果_{len(book.worksheets)+1}')
        sheet.freeze_panes = 'A2'
        for i, name in enumerate(names, 1):
            sheet.column_dimensions[get_column_letter(i)].width = min(50, max(20, len(name)*2+3))
        sheet.append([cell(sheet, name, True) for name in names])
        return sheet

    sheet = new_sheet()
    for row in cursor:
        if count and count % 1048575 == 0:
            sheet = new_sheet()
        sheet.append([cell(sheet, v) for v in row])
        count += 1
    with NamedTemporaryFile(dir=Path(target).parent, delete=False) as f:
        temp = Path(f.name)
    try:
        book.save(temp)
        temp.replace(target)
    finally:
        temp.unlink(missing_ok=True)
    return count


def query(options, sql, target=None):
    kind = options[0]
    if target and kind == 'sqlite' and Path(target).resolve() == Path(options[1]).resolve():
        raise ValueError('导出路径不能与数据库相同')
    statements = [s for s in sqlglot.parse(sql, read=kind) if s is not None]
    if len(statements) != 1 or not isinstance(statements[0], exp.Query) or statements[0].find(
            exp.DDL, exp.DML, exp.Into, exp.Lock, exp.Command):
        raise ValueError('请输入一条只读 SELECT 查询，可包含 WITH。')
    with closing(connect(*options)) as db:
        if kind == 'postgres':
            db.read_only = True
        elif kind == 'mysql':
            with db.cursor() as setup:
                setup.execute('START TRANSACTION READ ONLY')
        with closing(db.cursor(name='export_rows') if kind == 'postgres' else db.cursor()) as cur:
            cur.execute(sql)
            names = [col[0] for col in cur.description]
            if target:
                return export(cur, names, target)
            return names, cur.fetchmany(201)


def main():
    root = tk.Tk()
    root.title('SQL 查询与 Excel 导出')
    root.geometry('950x660')
    panel = ttk.Frame(root, padding=16)
    panel.pack(fill='both', expand=True)
    form = ttk.Frame(panel)
    form.pack(fill='x')
    fields = [tk.StringVar(value=v) for v in ('sqlite', ':memory:', 'localhost', '', '', '')]
    for i, label in enumerate(['数据库类型', '库名 / SQLite 文件', '主机', '端口（可留空）', '用户名', '密码']):
        r, c = divmod(i, 2)
        ttk.Label(form, text=label).grid(row=r, column=c*2, sticky='w', padx=6)
        widget = (ttk.Combobox(form, values=['sqlite','mysql','postgres'], state='readonly',
                               textvariable=fields[i]) if not i else
                  ttk.Entry(form, textvariable=fields[i], show='*' if i == 5 else ''))
        widget.grid(row=r, column=c*2+1, sticky='ew', pady=4)
        form.columnconfigure(c*2+1, weight=1)
    def browse():
        path = filedialog.askopenfilename()
        if path:
            fields[0].set('sqlite')
            fields[1].set(path)
    ttk.Button(form, text='选择 SQLite 文件', command=browse).grid(row=0,column=4,padx=6)
    ttk.Label(panel, text='SQL 查询    请使用只读账号，仅运行可信 SQL。导出会重新执行查询。').pack(anchor='w', pady=8)
    editor = tk.Text(panel, height=8, font=('Consolas', 12), undo=True)
    editor.pack(fill='x')
    editor.insert('1.0', "SELECT 1 AS 编号, '苹果' AS 商品, 12.5 AS 单价\nUNION ALL SELECT 2, '橙子', 8.0;")
    bar = ttk.Frame(panel)
    bar.pack(fill='x', pady=10)
    status = tk.StringVar(value='默认使用 SQLite 内存库，可直接预览示例')
    pool = ThreadPoolExecutor(1)
    def run(save):
        target = None
        if save:
            target = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel','*.xlsx')])
            if not target:
                return
            if Path(target).suffix.lower() != '.xlsx':
                return messagebox.showerror('格式错误','请选择 .xlsx 文件')
        for b in buttons:
            b.state(['disabled'])
        status.set('正在导出…' if save else '正在查询…')
        tree.delete(*tree.get_children())
        job = pool.submit(query, [v.get() for v in fields], editor.get('1.0','end-1c').strip(), target)
        def finish():
            if not job.done():
                root.after(100, finish)
                return
            for b in buttons:
                b.state(['!disabled'])
            try:
                result = job.result()
                if save:
                    status.set(f'已导出 {result} 行')
                    messagebox.showinfo('导出完成', f'{result} 行数据已保存到\n{target}')
                    return
                names, rows = result
                tree['columns'] = [f'c{i}' for i in range(len(names))]
                for key, name in zip(tree['columns'], names):
                    tree.heading(key, text=name)
                    tree.column(key, width=160)
                for row in rows[:200]:
                    tree.insert('', 'end', values=['NULL' if v is None else str(v)[:500] for v in row])
                status.set('仅显示前 200 行' if len(rows)>200 else f'共 {len(rows)} 行')
            except Exception as exc:
                status.set('操作失败')
                messagebox.showerror('操作失败', str(exc)[:1200])
        finish()
    buttons = []
    for save, label in enumerate(['预览前 200 行', '导出全部到 Excel']):
        button = ttk.Button(bar, text=label, command=lambda s=save: run(s))
        button.pack(side='left', padx=4)
        buttons.append(button)
    ttk.Label(bar, textvariable=status).pack(side='left', padx=12)
    tree = ttk.Treeview(panel, show='headings')
    for axis, side in [('x','bottom'),('y','right')]:
        scroll = ttk.Scrollbar(panel, orient='horizontal' if axis=='x' else 'vertical',
                               command=getattr(tree, axis+'view'))
        scroll.pack(side=side, fill=axis)
        tree[axis+'scrollcommand'] = scroll.set
    tree.pack(fill='both', expand=True)
    root.mainloop()


if __name__ == '__main__':
    main()

