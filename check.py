from app import query
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl import load_workbook
import sqlite3

with TemporaryDirectory() as folder:
    db = Path(folder)/'中文.db'
    con = sqlite3.connect(db)
    con.execute('create table items(id integer)')
    con.executemany('insert into items values (?)', [(i,) for i in range(250)])
    con.commit()
    con.close()
    opts = ('sqlite', str(db), '', '', '', '')
    sql = "WITH t AS (SELECT * FROM items) SELECT id, '=文本' AS 商品, 123456789012345678 AS 编号 FROM t"
    assert len(query(opts,sql)[1]) == 201
    target = Path(folder)/'test.xlsx'
    assert query(opts,sql,target) == 250
    ws = load_workbook(target).active
    assert ws.max_row == 251 and ws['B1'].value == '商品'
    assert ws['B2'].data_type == 's' and ws['C2'].value == '123456789012345678'
    for invalid in ['DELETE FROM items', 'SELECT 1; SELECT 2']:
        try:
            query(opts,invalid)
        except ValueError:
            continue
        raise AssertionError(invalid)
print('OK')
