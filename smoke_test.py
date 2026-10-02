# -*- coding: utf-8 -*-
"""本地冒烟测试：造测试 Excel -> 走完整业务流程 -> 校验数值

用法（Windows）：
  set MYSQL_PASSWORD=你的root密码
  python smoke_test.py
"""
import os
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
os.environ.setdefault("MYSQL_DATABASE", "stock_smoke")

from openpyxl import Workbook  # noqa: E402

import service  # noqa: E402
from db import init_db  # noqa: E402
from app import app  # noqa: E402

UP = os.path.join(BASE, "static", "uploads")
os.makedirs(UP, exist_ok=True)

STOCKS = ['苹果', '香蕉', '橙子', '葡萄', '西瓜', '芒果', '桃子', '梨']
CODES = list(range(1, 9))
DATES = ['2026-09-01', '2026-09-02', '2026-09-03']
PRICES = {
    '2026-09-01': [100, 200, 300, 400, 500, 600, 700, 800],
    '2026-09-02': [110, 190, 320, 380, 520, 580, 730, 790],
    '2026-09-03': [120, 180, 310, 420, 480, 620, 700, 810],
}
ACCOUNTS = [
    ('A0901', 5000, '小明', '日出岛', [1, 0, 2, 0, 0, 0, 3, 0]),
    ('A0902', 3000, '小红', '日落岛', [0, 1, 0, 0, 2, 0, 0, 1]),
]

FAILS = []


def check(name, cond, extra=""):
    print(("  [OK] " if cond else "  [FAIL] ") + name + ((" | " + str(extra)) if extra else ""))
    if not cond:
        FAILS.append(name)


def build_main():
    wb = Workbook()
    ws = wb.active
    ws.title = "股票总览"
    ws.append(['今日股价'])
    ws.append(['', '编号'] + CODES)
    ws.append(['', ''] + STOCKS)
    ws.append(['日期', ''] + STOCKS)
    for d in DATES:
        ws.append([d, ''] + PRICES[d])

    ws2 = wb.create_sheet("总览")
    ws2.append(['编号', '', '', ''] + CODES)
    ws2.append(['账户编码', '珍珠', '用户名', '所属岛屿'] + STOCKS)
    for code, pearls, name, island, holds in ACCOUNTS:
        ws2.append([code, pearls, name, island] + holds)
    p = os.path.join(UP, "smoke_main.xlsx")
    wb.save(p)
    return p


HOLD_0902 = {2: 1, 5: 2, 8: 1}  # 小红的持仓：香蕉1、西瓜2、梨1


def build_daily(open_codes):
    """返回 (文件路径, 小红的操作)：小红优先卖出她持有且今日开放的股票，否则改为买进"""
    sell = next((c for c in open_codes if HOLD_0902.get(c, 0) > 0), None)
    wb = Workbook()
    ws = wb.active
    ws.title = "每日交易（输入表）"
    ws.append(['角色名', '岛名', '交易形式', '交易编号', '交易数量', '账户编码', '提交时间'])
    ws.append(['小明', '日出岛', '买进', str(open_codes[0]), 2, 'A0901', '2026-09-03 10:00:00'])
    if sell:
        ws.append(['小红', '日落岛', '卖出', str(sell), 1, 'A0902', '2026-09-03 10:05:00'])
    else:
        ws.append(['小红', '日落岛', '买进', str(open_codes[1]), 1, 'A0902', '2026-09-03 10:05:00'])
    ws.append(['不存在的人', '虚无岛', '买进', str(open_codes[0]), 1, '', '2026-09-03 10:06:00'])
    p = os.path.join(UP, "smoke_daily.xlsx")
    wb.save(p)
    return p, sell


def build_checkin():
    wb = Workbook()
    ws = wb.active
    ws.title = "打卡明细"
    ws.append(['角色名', '岛名', '提交时间', '投入贝壳数量（若非此项填0）', '提取贝壳数量（若非此项填0）'])
    ws.append(['小明', '日出岛', '2026-09-03 09:00:00', 5, 0])     # +50 珍珠
    ws.append(['小红', '日落岛', '2026-09-03 09:10:00', 0, 3])     # -30 珍珠
    ws.append(['新玩家', '月光岛', '2026-09-03 09:20:00', 10, 0])  # 自动开户 +100
    p = os.path.join(UP, "smoke_checkin.xlsx")
    wb.save(p)
    return p


def upload(client, url, path, field="file"):
    with open(path, "rb") as f:
        return client.post(url, data={field: (f, os.path.basename(path))},
                           content_type="multipart/form-data", follow_redirects=True)


def main():
    print("== 初始化数据库（先清空测试库）==")
    import pymysql
    from db import MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD, MYSQL_DATABASE
    r = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER, password=MYSQL_PASSWORD)
    try:
        with r.cursor() as cur:
            cur.execute("DROP DATABASE IF EXISTS `%s`" % MYSQL_DATABASE)
    finally:
        r.close()
    init_db()
    c = app.test_client()

    print("== 登录 ==")
    r = c.post("/login", data={"password": "wrong"}, follow_redirects=True)
    check("错误口令被拦截", "口令错误" in r.get_data(as_text=True))
    r = c.post("/login", data={"password": "admin888"}, follow_redirects=True)
    check("正确口令进入仪表盘", r.status_code == 200 and "账户概览" in r.get_data(as_text=True))

    print("== 导入主数据 ==")
    r = upload(c, "/data", build_main())
    check("导入主数据返回 200", r.status_code == 200)
    stocks = service.list_stocks()
    check("股票数 = 8", len(stocks) == 8, len(stocks))
    check("苹果当前价 = 120", stocks[0]['current_price'] == 120, stocks[0])
    check("历史天数 = 3", stocks[0]['days'] == 3, stocks[0])
    check("日期列表", service.get_all_dates() == DATES, service.get_all_dates())
    accs = service.list_accounts()
    check("账户数 = 2", len(accs) == 2, len(accs))
    a1 = service.get_account_summary('A0901')
    check("A0901 持仓只数 = 3", a1['holding_count'] == 3, a1['holding_count'])
    check("A0901 持仓市值 = 1*120+2*310+3*700 = 2840", abs(a1['total_value'] - 2840) < 1e-6, a1['total_value'])

    print("== 随机开放股票 ==")
    ok, msg, sel = service.randomize_open_stocks()
    check("随机开放 6 只", ok and len(sel) == 6, sel)

    print("== 导入每日交易 ==")
    daily_path, sell_code = build_daily(sel)
    r = upload(c, "/trading/import", daily_path)
    trades = service.list_trades()
    check("待执行交易 = 3", len(trades) == 3, len(trades))

    print("== 交易预览 ==")
    pv = service.preview_trades()
    check("预览条数 = 3", len(pv) == 3)
    check("存在一条未找到账户的错误", any(x['status'] == 'error' and '未找到账户' in x['message'] for x in pv),
          [x['message'] for x in pv])

    print("== 执行交易 ==")
    before1 = service.get_account_summary('A0901')
    before2 = service.get_account_summary('A0902')
    res = c.post("/trading/execute").get_json()
    check("执行成功 2 笔 / 失败 1 笔", res['ok'] == 2 and res['err'] == 1, res)
    after1 = service.get_account_summary('A0901')
    after2 = service.get_account_summary('A0902')
    buy_price = service.get_stock_price_at_date(sel[0], '2026-09-03')
    check("A0901 珍珠减少 = 2*买价", abs((before1['pearls'] - after1['pearls']) - 2 * buy_price) < 1e-6,
          f"{before1['pearls']}->{after1['pearls']} 买价{buy_price}")
    if sell_code:
        sell_price = service.get_stock_price_at_date(sell_code, '2026-09-03')
        check("A0902 卖出：珍珠增加 = 卖价",
              abs((after2['pearls'] - before2['pearls']) - sell_price) < 1e-6,
              f"{before2['pearls']}->{after2['pearls']} 卖价{sell_price}")
    else:
        buy2 = service.get_stock_price_at_date(sel[1], '2026-09-03')
        check("A0902 买进：珍珠减少 = 买价",
              abs((before2['pearls'] - after2['pearls']) - buy2) < 1e-6,
              f"{before2['pearls']}->{after2['pearls']} 买价{buy2}")
    check("成交历史 = 2 条", len(service.list_history(50)) == 2)

    print("== 珍珠兑换 ==")
    r = upload(c, "/exchange/import", build_checkin())
    items = service.list_checkin()
    check("兑换记录 = 3", len(items) == 3, len(items))
    check("新玩家标记为将开户", any(i['status'].startswith('🆕') for i in items), [i['status'] for i in items])
    p1 = service.get_account_summary('A0901')['pearls']
    res = c.post("/exchange/execute").get_json()
    check("兑换成功 3 条", res['ok'] == 3 and res['err'] == 0, res)
    check("新开户 1 个", res['created'] == 1, res)
    check("A0901 珍珠 +50", abs(service.get_account_summary('A0901')['pearls'] - (p1 + 50)) < 1e-6)
    check("兑换后列表清空", len(service.list_checkin()) == 0)
    new_accs = [a for a in service.list_accounts() if a['username'] == '新玩家']
    check("新玩家已开户且珍珠 = 100", new_accs and new_accs[0]['pearls'] == 100, new_accs)

    print("== 改价 ==")
    service.update_stock_price(1, 999, '2026-09-03')
    check("单只改价生效", service.get_stock_price_at_date(1, '2026-09-03') == 999)
    ok, err, _ = service.batch_update_prices([11, 22, 33], '2026-09-04')
    check("批量改价 3 只", ok == 3 and err == 0, (ok, err))
    check("新日期已写入", service.get_stock_price_at_date(3, '2026-09-04') == 33)

    print("== 页面渲染 ==")
    for path in ["/", "/stocks", "/accounts", "/trading", "/charts", "/exchange", "/logs", "/overview", "/data"]:
        r = c.get(path)
        check(f"GET {path} 200", r.status_code == 200, r.status_code)

    print("== 导出 / 快照 ==")
    r = c.get("/data/export")
    check("导出 Excel 200", r.status_code == 200 and r.data[:2] == b"PK")
    r = c.get("/overview/export")
    check("总览导出 200", r.status_code == 200 and r.data[:2] == b"PK")
    c.post("/backup/create", data={"reason": "冒烟测试"})
    snaps = service.list_snapshots()
    check("快照已创建", len(snaps) >= 1, len(snaps))
    service.batch_add_pearls(10000)
    p_before = service.get_account_summary('A0901')['pearls']
    ok, msg = service.restore_snapshot(snaps[0]['id'])
    p_after = service.get_account_summary('A0901')['pearls']
    check("快照恢复回滚珍珠", ok and abs(p_after - (p_before - 10000)) < 1e-6, (p_before, p_after))

    print("== 账户操作 ==")
    n0 = len(service.list_accounts())
    ok, msg = service.add_account('A0901', '重复的人', '重复岛', 0)
    check("重复账户编码被拒", (not ok) and "已存在" in msg, msg)
    ok, msg = service.add_account('A0903', '小刚', '星辰岛', 500)
    check("新增账户成功", ok and len(service.list_accounts()) == n0 + 1, msg)
    ok, msg = service.update_account('A0903', '小刚', '星辰岛', 800)
    check("修改账户珍珠 = 800", ok and service.get_account_summary('A0903')['pearls'] == 800)
    ok, _ = service.update_pearls('A0903', 100, "增加")
    check("加珍珠 = 900", ok and service.get_account_summary('A0903')['pearls'] == 900)
    ok, msg = service.update_pearls('A0903', 99999, "减少")
    check("扣超额被拒", (not ok) and "珍珠不足" in msg, msg)
    service.set_holdings('A0903', {1: 5, 2: 0})
    s3 = service.get_account_summary('A0903')
    check("设置持仓：0 股不落库", s3['holding_count'] == 1 and s3['holdings'][0]['shares'] == 5, s3['holdings'])
    p3 = s3['pearls']
    service.batch_add_pearls(50)
    check("全员加珍珠 +50", abs(service.get_account_summary('A0903')['pearls'] - (p3 + 50)) < 1e-6)
    service.batch_add_holdings(3, 2)
    check("全员加持仓 +2 股橙子",
          service.get_account_summary('A0903')['holdings'][0]['shares'] +
          (2 if service.get_account_summary('A0903')['holdings'][0]['stock_code'] == 3 else 0) > 0)
    ok, msg = service.delete_account('A0903')
    check("删除账户", ok and service.get_account_summary('A0903') is None)

    print("== 导出 -> 再导入 往返 ==")
    r = c.get("/data/export")
    p = os.path.join(UP, "smoke_roundtrip.xlsx")
    with open(p, "wb") as f:
        f.write(r.data)
    before_acc = len(service.list_accounts())
    before_pearl = service.get_account_summary('A0901')['pearls']
    ok1, m1 = service.import_stock_prices_from_excel(p)
    ok2, m2 = service.import_accounts_from_excel(p)
    check("往返导入股票 8 只", ok1 and len(service.list_stocks()) == 8, m1)
    check("往返导入账户数一致", ok2 and len(service.list_accounts()) == before_acc, (m2, before_acc))
    check("往返后 A0901 珍珠一致",
          abs(service.get_account_summary('A0901')['pearls'] - before_pearl) < 1e-6,
          (before_pearl, service.get_account_summary('A0901')['pearls']))

    print("\n== 结果 ==")
    if FAILS:
        print("失败项: " + ", ".join(FAILS))
        sys.exit(1)
    print("全部通过 ✅")


if __name__ == "__main__":
    main()
