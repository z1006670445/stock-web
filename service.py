# -*- coding: utf-8 -*-
"""业务逻辑层：由桌面版 core.py / gui.py 移植，存储改为 MySQL

业务口径严格对齐桌面版「夏日股票交易系统 4.0」：
  - 珍珠：1 贝壳 = 10 珍珠
  - 交易：仅今日开放股票可交易，单日 1-5 股
  - 匹配账户：角色名精确(忽略大小写) -> 同岛模糊 -> 全表模糊
  - 股价：按日期序列保存，当前价 = 最新日期的价格
"""
import os
import re
import io
import json
import random
from contextlib import closing
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook, load_workbook

from db import get_conn

BUY = "买进"
SELL = "卖出"


# ==================== 基础工具 ====================
def _normalize_date(date_str):
    """统一为 YYYY-MM-DD；支持 2026/6/28 0:00:00、2026-6-28、2026年6月28日"""
    if not date_str:
        return None
    date_str = str(date_str).strip()
    if re.match(r'^\d{4}-\d{1,2}-\d{1,2}$', date_str):
        p = date_str.split('-')
        return f"{p[0]}-{int(p[1]):02d}-{int(p[2]):02d}"
    if '/' in date_str:
        d = date_str.split(' ')[0]
        p = d.split('/')
        if len(p) == 3:
            try:
                return f"{int(p[0]):04d}-{int(p[1]):02d}-{int(p[2]):02d}"
            except Exception:
                pass
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日', date_str)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    try:
        return pd.to_datetime(date_str).strftime("%Y-%m-%d")
    except Exception:
        return date_str if re.match(r'^\d{4}-\d{2}-\d{2}$', date_str) else None


def _to_int(v, default=0):
    try:
        if v is None:
            return default
        s = str(v).strip()
        if s == '' or s.lower() == 'nan':
            return default
        n = re.findall(r'-?\d+', s)
        return int(n[0]) if n else default
    except Exception:
        return default


def _to_float(v, default=0.0):
    try:
        if v is None:
            return default
        s = str(v).strip()
        if s == '' or s.lower() == 'nan':
            return default
        return float(s)
    except Exception:
        return default


def _clean(v):
    s = str(v).strip() if v is not None else ''
    return '' if s.lower() == 'nan' else s


# ==================== 日志 ====================
def log(message, level="info", conn=None):
    own = conn is None
    c = conn or get_conn()
    try:
        with c.cursor() as cur:
            cur.execute(
                "INSERT INTO logs (ts, level, message) VALUES (%s, %s, %s)",
                (datetime.now(), level, message),
            )
            cur.execute("DELETE FROM logs WHERE id NOT IN (SELECT id FROM (SELECT id FROM logs ORDER BY id DESC LIMIT 500) t)")
    finally:
        if own:
            c.close()


def list_logs(level="全部"):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            if level and level != "全部":
                cur.execute("SELECT * FROM logs WHERE level=%s ORDER BY id DESC LIMIT 500", (level,))
            else:
                cur.execute("SELECT * FROM logs ORDER BY id DESC LIMIT 500")
            return cur.fetchall()


def clear_logs():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM logs")


# ==================== 股票 ====================
def list_stocks():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM stocks ORDER BY code")
            stocks = cur.fetchall()
            cur.execute(
                "SELECT stock_code, MIN(price_date) f, MAX(price_date) l, COUNT(*) n "
                "FROM stock_prices GROUP BY stock_code"
            )
            agg = {r['stock_code']: r for r in cur.fetchall()}
    out = []
    for s in stocks:
        a = agg.get(s['code'], {})
        out.append({
            'code': s['code'],
            'name': s['name'],
            'current_price': s['current_price'],
            'days': a.get('n', 0),
            'first_date': a['f'].strftime("%Y-%m-%d") if a.get('f') else '-',
            'last_date': a['l'].strftime("%Y-%m-%d") if a.get('l') else '-',
        })
    return out


def get_stock_name_map():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT code, name FROM stocks")
            rows = cur.fetchall()
    return {r['name']: r['code'] for r in rows}, {r['code']: r['name'] for r in rows}


def get_all_dates():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT DISTINCT price_date FROM stock_prices ORDER BY price_date")
            return [r['price_date'].strftime("%Y-%m-%d") for r in cur.fetchall()]


def get_stock_price_at_date(code, date):
    d = _normalize_date(date)
    if not d:
        return None
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute(
                "SELECT price FROM stock_prices WHERE stock_code=%s AND price_date=%s",
                (code, d),
            )
            r = cur.fetchone()
    return r['price'] if r else None


def update_stock_price(code, price, date=None, conn=None):
    own = conn is None
    c = conn or get_conn()
    try:
        with c.cursor() as cur:
            cur.execute("SELECT name FROM stocks WHERE code=%s", (code,))
            s = cur.fetchone()
            if not s:
                return False, "股票不存在"
            if date:
                d = _normalize_date(date)
                if not d:
                    return False, f"无效的日期格式: {date}"
                cur.execute(
                    "INSERT INTO stock_prices (stock_code, price_date, price) VALUES (%s,%s,%s) "
                    "ON DUPLICATE KEY UPDATE price=%s",
                    (code, d, price, price),
                )
                cur.execute(
                    "SELECT price FROM stock_prices WHERE stock_code=%s ORDER BY price_date DESC LIMIT 1",
                    (code,),
                )
                latest = cur.fetchone()['price']
                cur.execute("UPDATE stocks SET current_price=%s WHERE code=%s", (latest, code))
                return True, f"已更新 {s['name']} 在 {d} 的价格（当前最新价: {latest:.0f}）"
            cur.execute(
                "UPDATE stock_prices SET price=%s WHERE stock_code=%s "
                "ORDER BY price_date DESC LIMIT 1",
                (price, code),
            )
            cur.execute("UPDATE stocks SET current_price=%s WHERE code=%s", (price, code))
            return True, f"价格已更新为 {price:.0f}"
    finally:
        if own:
            c.close()


def batch_update_prices(prices, date):
    ok = err = 0
    msgs = []
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT code FROM stocks ORDER BY code")
            codes = [r['code'] for r in cur.fetchall()]
            n = min(len(prices), len(codes))
            for i in range(n):
                s, m = update_stock_price(codes[i], prices[i], date, conn=c)
                if s:
                    ok += 1
                else:
                    err += 1
                msgs.append(m)
    return ok, err, msgs


def import_stock_prices_from_excel(path):
    """解析「股票总览」sheet（逻辑等同桌面版 load_stock_prices）"""
    try:
        df = pd.read_excel(path, sheet_name="股票总览", header=None, dtype=str)
        CODE_ROW, NAME_ROW = 1, 2
        title_row_idx = None
        for idx in range(3, min(20, len(df))):
            if '日期' in df.iloc[idx].astype(str).tolist():
                title_row_idx = idx
                break
        if title_row_idx is None:
            title_row_idx = 3

        stock_names, name_cols = [], []
        for col_idx in range(1, len(df.columns)):
            v = df.iloc[NAME_ROW, col_idx]
            name_str = _clean(v)
            if name_str and not name_str.startswith('=') and not name_str.isdigit() \
                    and name_str not in ['日期', '日期(年/月/日)']:
                stock_names.append(name_str)
                name_cols.append(col_idx)
        if not stock_names:
            return False, "未找到股票名称"

        stock_codes = []
        for col_idx in name_cols:
            code_str = _clean(df.iloc[CODE_ROW, col_idx])
            if not code_str:
                code = _to_int(df.iloc[0, col_idx], col_idx)
            else:
                try:
                    code = int(float(code_str))
                except Exception:
                    n = re.findall(r'\d+', code_str)
                    code = int(n[0]) if n else col_idx
            stock_codes.append(code)

        data_start = title_row_idx + 1
        dates = []
        for idx in range(data_start, len(df)):
            dv = df.iloc[idx, 0]
            d = _normalize_date(_clean(dv))
            if d:
                dates.append(d)

        with closing(get_conn()) as c:
            with c.cursor() as cur:
                cur.execute("DELETE FROM stock_prices")
                cur.execute("DELETE FROM stocks")
                inserted = 0
                for i, name in enumerate(stock_names):
                    code = stock_codes[i] if i < len(stock_codes) else i + 1
                    col_idx = name_cols[i]
                    prices = []
                    for row_idx in range(data_start, len(df)):
                        if col_idx < len(df.columns):
                            pv = df.iloc[row_idx, col_idx]
                            s = _clean(pv)
                            if s:
                                try:
                                    prices.append(float(s))
                                except Exception:
                                    continue
                    cur.execute(
                        "INSERT INTO stocks (code, name, current_price) VALUES (%s,%s,%s) "
                        "ON DUPLICATE KEY UPDATE name=%s",
                        (code, name, prices[-1] if prices else 0, name),
                    )
                    for k, p in enumerate(prices):
                        d = dates[k] if k < len(dates) else None
                        if not d:
                            continue
                        cur.execute(
                            "INSERT INTO stock_prices (stock_code, price_date, price) VALUES (%s,%s,%s) "
                            "ON DUPLICATE KEY UPDATE price=%s",
                            (code, d, p, p),
                        )
                    if prices:
                        inserted += 1
        return True, f"成功导入 {inserted} 只股票"
    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, f"导入失败: {e}"


# ==================== 账户 ====================
def import_accounts_from_excel(path):
    """解析「总览」sheet（逻辑等同桌面版 load_accounts）"""
    try:
        df = pd.read_excel(path, sheet_name="总览", header=1)
        cols = df.columns.tolist()
        acc_col = pearl_col = user_col = island_col = None
        for i, col in enumerate(cols):
            cs = str(col).strip()
            if '账户编码' in cs:
                acc_col = i
            elif '珍珠' in cs:
                pearl_col = i
            elif '用户名' in cs:
                user_col = i
            elif '所属岛屿' in cs:
                island_col = i
        acc_col = 0 if acc_col is None else acc_col
        pearl_col = 1 if pearl_col is None else pearl_col
        user_col = 2 if user_col is None else user_col
        island_col = 3 if island_col is None else island_col

        name_to_code, _ = get_stock_name_map()
        used = {acc_col, pearl_col, user_col, island_col}
        stock_cols = [i for i in range(len(cols)) if i not in used]

        with closing(get_conn()) as c:
            with c.cursor() as cur:
                cur.execute("DELETE FROM holdings")
                cur.execute("DELETE FROM accounts")
                count = 0
                for _, row in df.iterrows():
                    acc_code = _clean(row.iloc[acc_col])
                    if not acc_code:
                        continue
                    pearls = _to_int(row.iloc[pearl_col], 0)
                    username = _clean(row.iloc[user_col])
                    island = _clean(row.iloc[island_col])
                    if not username or not island:
                        continue
                    cur.execute(
                        "INSERT INTO accounts (account_code, username, island, pearls) VALUES (%s,%s,%s,%s) "
                        "ON DUPLICATE KEY UPDATE username=%s, island=%s, pearls=%s",
                        (acc_code, username, island, pearls, username, island, pearls),
                    )
                    for ci in stock_cols:
                        col_name = str(cols[ci]).strip()
                        shares = _to_int(row.iloc[ci], 0)
                        if shares > 0:
                            code = name_to_code.get(col_name)
                            if code is None:
                                for nm, cd in name_to_code.items():
                                    if col_name in nm or nm in col_name:
                                        code = cd
                                        break
                            if code is not None:
                                cur.execute(
                                    "INSERT INTO holdings (account_code, stock_code, shares) VALUES (%s,%s,%s) "
                                    "ON DUPLICATE KEY UPDATE shares=%s",
                                    (acc_code, code, shares, shares),
                                )
                    count += 1
        if count == 0:
            return False, "未找到有效账户"
        return True, f"成功导入 {count} 个账户"
    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, f"导入失败: {e}"


def find_account_by_role(role_name, island):
    if not role_name:
        return None
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute(
                "SELECT account_code FROM accounts WHERE LOWER(username)=LOWER(%s) LIMIT 1",
                (role_name,),
            )
            r = cur.fetchone()
            if r:
                return r['account_code']
            if island:
                cur.execute(
                    "SELECT account_code, username FROM accounts WHERE LOWER(island)=LOWER(%s)",
                    (island,),
                )
                for r in cur.fetchall():
                    u = r['username'] or ''
                    if (role_name in u) or (u and u in role_name):
                        return r['account_code']
            cur.execute("SELECT account_code, username FROM accounts")
            for r in cur.fetchall():
                u = r['username'] or ''
                if u and ((role_name in u) or (u in role_name)):
                    return r['account_code']
    return None


def get_account_summary(code):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM accounts WHERE account_code=%s", (code,))
            a = cur.fetchone()
            if not a:
                return None
            cur.execute(
                "SELECT h.stock_code, h.shares, s.name, s.current_price "
                "FROM holdings h LEFT JOIN stocks s ON s.code=h.stock_code WHERE h.account_code=%s",
                (code,),
            )
            hs = cur.fetchall()
    total_value = 0.0
    detail = []
    for h in hs:
        price = h['current_price'] or 0
        value = price * h['shares']
        total_value += value
        detail.append({
            'stock_code': h['stock_code'],
            'stock': h['name'] or f"股票{h['stock_code']}",
            'shares': h['shares'],
            'price': price,
            'value': value,
        })
    return {
        'account_code': a['account_code'],
        'username': a['username'],
        'island': a['island'],
        'pearls': a['pearls'],
        'total_value': total_value,
        'total_assets': a['pearls'] + total_value,
        'holdings': detail,
        'holding_count': len(detail),
    }


def list_accounts(search="", sort=0):
    """账户列表（含汇总）。holdings 明细一次查询后在内存分组，避免逐账户查库"""
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            sql = "SELECT * FROM accounts"
            args = []
            if search:
                sql += " WHERE LOWER(username) LIKE %s OR LOWER(island) LIKE %s OR LOWER(account_code) LIKE %s"
                kw = f"%{search.lower()}%"
                args = [kw, kw, kw]
            cur.execute(sql, args)
            rows = list(cur.fetchall())
            if not rows:
                return []
            cur.execute(
                "SELECT h.account_code, h.stock_code, h.shares, s.name, s.current_price "
                "FROM holdings h LEFT JOIN stocks s ON s.code=h.stock_code"
            )
            hold_map = {}
            for r in cur.fetchall():
                hold_map.setdefault(r['account_code'], []).append({
                    'stock_code': r['stock_code'],
                    'stock': r['name'] or f"股票{r['stock_code']}",
                    'shares': r['shares'],
                    'price': r['current_price'] or 0,
                })

    if sort == 1:
        rows.sort(key=lambda r: r['username'] or '')
    elif sort == 2:
        rows.sort(key=lambda r: r['island'] or '')
    else:
        rows.sort(key=lambda r: r['account_code'])

    out = []
    for a in rows:
        detail = []
        total_value = 0.0
        for h in hold_map.get(a['account_code'], []):
            value = h['price'] * h['shares']
            total_value += value
            detail.append({**h, 'value': value})
        out.append({
            'account_code': a['account_code'],
            'username': a['username'],
            'island': a['island'],
            'pearls': a['pearls'],
            'total_value': total_value,
            'total_assets': a['pearls'] + total_value,
            'holdings': detail,
            'holding_count': len(detail),
        })
    return out


def add_account(code, username, island, pearls):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT 1 FROM accounts WHERE account_code=%s", (code,))
            if cur.fetchone():
                return False, "账户编码已存在"
            cur.execute(
                "INSERT INTO accounts (account_code, username, island, pearls) VALUES (%s,%s,%s,%s)",
                (code, username, island, pearls),
            )
    return True, "添加成功"


def update_account(code, username, island, pearls):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT 1 FROM accounts WHERE account_code=%s", (code,))
            if not cur.fetchone():
                return False, "账户不存在"
            cur.execute(
                "SELECT account_code FROM accounts WHERE account_code<>%s AND username=%s",
                (code, username),
            )
            dup = cur.fetchone()
            if dup:
                return False, f"角色名 '{username}' 已被账户 {dup['account_code']} 使用"
            cur.execute(
                "UPDATE accounts SET username=%s, island=%s, pearls=%s WHERE account_code=%s",
                (username, island, pearls, code),
            )
    return True, "账户已更新"


def delete_account(code):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM holdings WHERE account_code=%s", (code,))
            cur.execute("DELETE FROM accounts WHERE account_code=%s", (code,))
            return True, "账户已删除"


def update_pearls(code, amount, operation):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM accounts WHERE account_code=%s", (code,))
            a = cur.fetchone()
            if not a:
                return False, "账户不存在"
            if operation == "增加":
                v = a['pearls'] + amount
            elif operation == "减少":
                if a['pearls'] < amount:
                    return False, "珍珠不足"
                v = a['pearls'] - amount
            else:
                return False, "未知操作"
            cur.execute("UPDATE accounts SET pearls=%s WHERE account_code=%s", (v, code))
    return True, f"当前珍珠: {v:.0f}"


def set_holdings(code, holdings):
    """holdings: {stock_code: shares}，0 股不保存"""
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM holdings WHERE account_code=%s", (code,))
            for sc, sh in holdings.items():
                sh = int(sh or 0)
                if sh > 0:
                    cur.execute(
                        "INSERT INTO holdings (account_code, stock_code, shares) VALUES (%s,%s,%s) "
                        "ON DUPLICATE KEY UPDATE shares=%s",
                        (code, int(sc), sh, sh),
                    )
    return True, "持仓已更新"


def batch_add_pearls(amount):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("UPDATE accounts SET pearls=pearls+%s", (amount,))
            cur.execute("SELECT COUNT(*) n FROM accounts")
            return cur.fetchone()['n']


def batch_add_holdings(stock_code, shares):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT account_code FROM accounts")
            codes = [r['account_code'] for r in cur.fetchall()]
            for code in codes:
                cur.execute(
                    "INSERT INTO holdings (account_code, stock_code, shares) VALUES (%s,%s,%s) "
                    "ON DUPLICATE KEY UPDATE shares=shares+%s",
                    (code, stock_code, shares, shares),
                )
            return len(codes)


# ==================== 开放股票 ====================
def get_open_stocks():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT stock_code FROM open_stocks ORDER BY stock_code")
            return [r['stock_code'] for r in cur.fetchall()]


def randomize_open_stocks():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT code FROM stocks")
            available = [r['code'] for r in cur.fetchall()]
            if not available:
                return False, "请先加载股票数据", []
            if len(available) <= 6:
                selected = sorted(available)
            else:
                selected = sorted(random.sample(available, 6))
            cur.execute("DELETE FROM open_stocks")
            for code in selected:
                cur.execute("INSERT INTO open_stocks (stock_code) VALUES (%s)", (code,))
            _, code_to_name = get_stock_name_map()
            names = [f"{code}.{code_to_name.get(code, '未知')}" for code in selected]
    return True, f"🎲 已随机选出 {len(selected)} 只股票: {' | '.join(names)}", selected


def clear_open_stocks():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM open_stocks")


def get_open_stocks_display():
    codes = get_open_stocks()
    if not codes:
        return "暂无开放股票（请点击「随机开放股票」按钮）"
    _, code_to_name = get_stock_name_map()
    return " | ".join([f"{c}.{code_to_name.get(c, f'股票{c}')}" for c in codes])


# ==================== 每日交易 ====================
def list_trades():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM daily_trades ORDER BY id")
            rows = cur.fetchall()
    for r in rows:
        r['trade_date'] = r['trade_date'].strftime("%Y-%m-%d") if r['trade_date'] else ''
    return rows


def add_trade(role, island, trade_type, stock_code, shares, trade_date=None):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute(
                "INSERT INTO daily_trades (role_name, island, trade_type, stock_code, shares, trade_date, account_code) "
                "VALUES (%s,%s,%s,%s,%s,%s,%s)",
                (role, island, trade_type, stock_code, shares,
                 trade_date or datetime.now().strftime("%Y-%m-%d"), ""),
            )
    return True, "已添加"


def remove_trade(tid):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM daily_trades WHERE id=%s", (tid,))


def clear_trades():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM daily_trades")


def import_daily_trades(path):
    try:
        try:
            df = pd.read_excel(path, sheet_name="每日交易（输入表）")
        except Exception:
            df = pd.read_excel(path, sheet_name=0)
        trades = []
        for _, row in df.iterrows():
            role = _clean(row.get('角色名', ''))
            if not role:
                continue
            island = _clean(row.get('岛名', ''))
            ttype = BUY if '买' in _clean(row.get('交易形式', '')) else SELL
            stock_info = str(row.get('交易编号', ''))
            nums = re.findall(r'\d+', stock_info)
            if not nums:
                stock_info = str(row.get('交易编号（注意看今日开放的是几号）', ''))
                nums = re.findall(r'\d+', stock_info)
            if not nums:
                continue
            stock_code = int(nums[0])
            qty = str(row.get('交易数量', ''))
            qn = re.findall(r'\d+', qty)
            if not qn:
                qn = re.findall(r'\d+', str(row.get('交易数量（单日最多交易5股）', '')))
            shares = int(qn[0]) if qn else 1
            account_code = _clean(row.get('账户编码', ''))
            st = _clean(row.get('提交时间', ''))
            trade_date = _normalize_date(st[:10]) if st else None
            if not trade_date:
                trade_date = datetime.now().strftime("%Y-%m-%d")
            trades.append((role, island, ttype, stock_code, shares, trade_date, account_code))

        with closing(get_conn()) as c:
            with c.cursor() as cur:
                cur.execute("DELETE FROM daily_trades")
                for t in trades:
                    cur.execute(
                        "INSERT INTO daily_trades (role_name, island, trade_type, stock_code, shares, trade_date, account_code) "
                        "VALUES (%s,%s,%s,%s,%s,%s,%s)", t)
        return True, f"成功导入 {len(trades)} 条交易"
    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, f"导入失败: {e}"


def preview_trades():
    """等同桌面版 preview_trades"""
    open_stocks = get_open_stocks()
    trades = list_trades()
    results = []
    if not open_stocks:
        for t in trades:
            results.append({
                'id': t['id'], 'role': t['role_name'], 'island': t['island'], 'type': t['trade_type'],
                'stock_code': t['stock_code'], 'shares': t['shares'], 'status': 'error',
                'message': '❌ 没有开放的股票', 'account_code': '', 'stock_name': '',
                'price': 0, 'total': 0, 'pearls_after': 0,
            })
        return results

    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT code, name, current_price FROM stocks")
            stocks = {r['code']: r for r in cur.fetchall()}
        for t in trades:
            r = {
                'id': t['id'], 'role': t['role_name'], 'island': t['island'], 'type': t['trade_type'],
                'stock_code': t['stock_code'], 'shares': t['shares'], 'status': 'pending',
                'message': '', 'account_code': '', 'stock_name': '', 'price': 0, 'total': 0,
                'pearls_after': 0,
            }
            if t['stock_code'] not in open_stocks:
                r['status'] = 'error'
                r['message'] = f"❌ 股票 {t['stock_code']} 今日未开放"
                results.append(r)
                continue
            code = find_account_by_role(t['role_name'], t['island'])
            if not code:
                r['status'] = 'error'
                r['message'] = f"❌ 未找到账户: {t['role_name']} @ {t['island']}"
                results.append(r)
                continue
            summary = get_account_summary(code)
            r['account_code'] = code
            if t['stock_code'] not in stocks:
                r['status'] = 'error'
                r['message'] = f"❌ 股票编号 {t['stock_code']} 不存在"
                results.append(r)
                continue
            stock = stocks[t['stock_code']]
            r['stock_name'] = stock['name']
            r['price'] = stock['current_price']
            r['total'] = stock['current_price'] * t['shares']
            if t['trade_type'] == BUY:
                if summary['pearls'] < r['total']:
                    r['status'] = 'error'
                    r['message'] = f"❌ 珍珠不足: 需要 {r['total']:.0f}"
                else:
                    r['status'] = 'success'
                    r['pearls_after'] = summary['pearls'] - r['total']
                    r['message'] = f"✅ 买入 {stock['name']} {t['shares']}股"
            else:
                cur_hold = 0
                for h in summary['holdings']:
                    if h['stock_code'] == t['stock_code']:
                        cur_hold = h['shares']
                if cur_hold < t['shares']:
                    r['status'] = 'error'
                    r['message'] = "❌ 持仓不足"
                else:
                    r['status'] = 'success'
                    r['pearls_after'] = summary['pearls'] + r['total']
                    r['message'] = f"✅ 卖出 {stock['name']} {t['shares']}股"
            results.append(r)
    return results


def execute_trades():
    """等同桌面版 execute_trades，整批事务"""
    open_stocks = get_open_stocks()
    trades = list_trades()
    logs = []
    success = error = 0
    if not open_stocks:
        return {"ok": 0, "err": len(trades), "logs": ["❌ 没有开放的股票"]}

    conn = get_conn()
    try:
        conn.begin()
        with conn.cursor() as cur:
            cur.execute("SELECT code, name, current_price FROM stocks")
            stocks = {r['code']: r for r in cur.fetchall()}

            for t in trades:
                if t['stock_code'] not in open_stocks:
                    error += 1
                    logs.append(f"❌ {t['role_name']}: 股票 {t['stock_code']} 未开放")
                    continue
                code = find_account_by_role(t['role_name'], t['island'])
                if not code:
                    error += 1
                    logs.append(f"❌ 未找到账户: {t['role_name']} @ {t['island']}")
                    continue
                stock = stocks.get(t['stock_code'])
                if not stock:
                    error += 1
                    logs.append(f"❌ {t['role_name']}: 股票不存在")
                    continue
                cur.execute("SELECT * FROM accounts WHERE account_code=%s FOR UPDATE", (code,))
                acc = cur.fetchone()
                trade_date = t['trade_date'] or datetime.now().strftime("%Y-%m-%d")
                if t['trade_type'] == BUY:
                    cost = stock['current_price'] * t['shares']
                    if acc['pearls'] < cost:
                        error += 1
                        logs.append(f"❌ {acc['username']}: 珍珠不足")
                        continue
                    cur.execute("UPDATE accounts SET pearls=pearls-%s WHERE account_code=%s", (cost, code))
                    cur.execute(
                        "INSERT INTO holdings (account_code, stock_code, shares) VALUES (%s,%s,%s) "
                        "ON DUPLICATE KEY UPDATE shares=shares+%s",
                        (code, t['stock_code'], t['shares'], t['shares']),
                    )
                    pearls_after = acc['pearls'] - cost
                    msg = f"✅ [{acc['username']}] 买入 {stock['name']} {t['shares']}股"
                else:
                    cur.execute(
                        "SELECT shares FROM holdings WHERE account_code=%s AND stock_code=%s",
                        (code, t['stock_code']),
                    )
                    h = cur.fetchone()
                    current = h['shares'] if h else 0
                    if current < t['shares']:
                        error += 1
                        logs.append(f"❌ {acc['username']}: 持仓不足")
                        continue
                    revenue = stock['current_price'] * t['shares']
                    cur.execute("UPDATE accounts SET pearls=pearls+%s WHERE account_code=%s", (revenue, code))
                    left = current - t['shares']
                    if left == 0:
                        cur.execute(
                            "DELETE FROM holdings WHERE account_code=%s AND stock_code=%s",
                            (code, t['stock_code']),
                        )
                    else:
                        cur.execute(
                            "UPDATE holdings SET shares=%s WHERE account_code=%s AND stock_code=%s",
                            (left, code, t['stock_code']),
                        )
                    pearls_after = acc['pearls'] + revenue
                    msg = f"✅ [{acc['username']}] 卖出 {stock['name']} {t['shares']}股"

                cur.execute(
                    "INSERT INTO trade_history (trade_date, account_code, role, stock, trade_type, shares, price, total, pearls_after, created_at) "
                    "VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                    (trade_date, code, t['role_name'], stock['name'], t['trade_type'], t['shares'],
                     stock['current_price'], stock['current_price'] * t['shares'], pearls_after, datetime.now()),
                )
                success += 1
                logs.append(msg)
        conn.commit()
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()
    return {"ok": success, "err": error, "logs": logs}


# ==================== 珍珠兑换 ====================
def generate_account_code(submit_time, pending=None):
    try:
        s = str(submit_time)
        date_part = s.split(' ')[0] if ' ' in s else s[:10]
        dt = datetime.strptime(date_part, "%Y-%m-%d")
    except Exception:
        dt = datetime.now()
    prefix = f"A{dt.strftime('%m%d')}"
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT account_code FROM accounts WHERE account_code LIKE %s", (prefix + "%",))
            numbers = []
            for r in cur.fetchall():
                tail = r['account_code'][len(prefix):]
                if tail.isdigit():
                    numbers.append(int(tail))
            for p in (pending or []):
                if p.startswith(prefix) and p[len(prefix):].isdigit():
                    numbers.append(int(p[len(prefix):]))
    new_num = max(numbers) + 1 if numbers else 1
    return f"{prefix}{new_num:02d}"


def list_checkin():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM checkin_items ORDER BY id")
            rows = cur.fetchall()
    out = []
    for r in rows:
        code = find_account_by_role(r['role_name'], r['island'])
        item = dict(r)
        item['matched'] = bool(code)
        item['account_code'] = code or ''
        if code:
            item['status'] = '✅ 已匹配'
        elif r['invest'] > 0:
            item['status'] = '🆕 将自动开户'
        else:
            item['status'] = '❌ 未匹配（需先充值）'
        out.append(item)
    return out


def import_checkin(path):
    try:
        df = pd.read_excel(path, sheet_name="打卡明细")
        items = []
        for _, row in df.iterrows():
            role = _clean(row.get('角色名', ''))
            if not role:
                continue
            island = _clean(row.get('岛名', ''))
            submit_time = _clean(row.get('提交时间', '')) or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            invest = _to_int(row.get('投入贝壳数量（若非此项填0）', 0), 0)
            withdraw = _to_int(row.get('提取贝壳数量（若非此项填0）', 0), 0)
            if invest == 0 and withdraw == 0:
                continue
            items.append((role, island, invest, withdraw, submit_time, datetime.now()))
        with closing(get_conn()) as c:
            with c.cursor() as cur:
                cur.execute("DELETE FROM checkin_items")
                for it in items:
                    cur.execute(
                        "INSERT INTO checkin_items (role_name, island, invest, withdraw, submit_time, created_at) "
                        "VALUES (%s,%s,%s,%s,%s,%s)", it)
        return True, f"成功加载 {len(items)} 条兑换记录"
    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, f"加载兑换数据失败: {e}"


def remove_checkin(iid):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM checkin_items WHERE id=%s", (iid,))


def clear_checkin():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("DELETE FROM checkin_items")


def preview_exchange():
    """等同桌面版 preview_pearl_exchange"""
    items = list_checkin()
    pending = []
    results = []
    for it in items:
        code = it['account_code']
        will_create = False
        if not code and it['invest'] > 0:
            code = generate_account_code(it['submit_time'], pending)
            will_create = True
            pending.append(code)
        r = {
            'id': it['id'],
            'role_name': it['role_name'],
            'island': it['island'],
            'invest_shells': it['invest'],
            'withdraw_shells': it['withdraw'],
            'invest_pearls': it['invest'] * 10,
            'withdraw_pearls': it['withdraw'] * 10,
            'account_code': code,
            'will_create': will_create,
            'status': 'success',
            'message': '',
            'pearls_before': 0,
            'pearls_after': 0,
        }
        if code and it['matched']:
            summary = get_account_summary(code)
            r['pearls_before'] = summary['pearls']
            change = r['invest_pearls'] - r['withdraw_pearls']
            r['pearls_after'] = summary['pearls'] + change
            if change < 0 and summary['pearls'] < abs(change):
                r['status'] = 'error'
                r['message'] = f"❌ 珍珠不足: 需要 {abs(change)} 珍珠，持有 {summary['pearls']:.0f}"
            else:
                if change > 0:
                    r['message'] = f"✅ 充值 {change} 珍珠"
                elif change < 0:
                    r['message'] = f"✅ 扣除 {abs(change)} 珍珠"
                else:
                    r['message'] = "⏸️ 无变化"
        elif will_create and it['invest'] > 0:
            r['message'] = f"🆕 新开户并充值 {r['invest_pearls']} 珍珠"
            r['pearls_after'] = r['invest_pearls']
        else:
            r['status'] = 'error'
            r['message'] = f"❌ 未找到账户: {it['role_name']} @ {it['island']}（需先充值开户）"
        results.append(r)
    return results


def execute_exchange():
    """等同桌面版 execute_pearl_exchange，整批事务，执行后清空列表"""
    items = list_checkin()
    pending = []
    plan = []
    for it in items:
        code = it['account_code']
        will_create = False
        if not code and it['invest'] > 0:
            code = generate_account_code(it['submit_time'], pending)
            will_create = True
            pending.append(code)
        plan.append({
            'role_name': it['role_name'], 'island': it['island'],
            'invest_pearls': it['invest'] * 10, 'withdraw_pearls': it['withdraw'] * 10,
            'account_code': code, 'will_create': will_create,
            'invest_shells': it['invest'], 'withdraw_shells': it['withdraw'],
        })

    conn = get_conn()
    success = error = created = 0
    total_invest = total_withdraw = 0
    logs = []
    try:
        conn.begin()
        with conn.cursor() as cur:
            for p in plan:
                if not p['account_code']:
                    error += 1
                    logs.append(f"❌ 未找到账户: {p['role_name']} @ {p['island']}")
                    continue
                if p['will_create']:
                    cur.execute(
                        "INSERT INTO accounts (account_code, username, island, pearls) VALUES (%s,%s,%s,%s)",
                        (p['account_code'], p['role_name'], p['island'], 0),
                    )
                    created += 1
                    logs.append(f"🆕 新开户: {p['role_name']} @ {p['island']} (编码: {p['account_code']})")
                change = p['invest_pearls'] - p['withdraw_pearls']
                if change:
                    cur.execute(
                        "UPDATE accounts SET pearls=pearls+%s WHERE account_code=%s",
                        (change, p['account_code']),
                    )
                if change > 0:
                    total_invest += change
                    logs.append(f"✅ {p['role_name']}: 充值 {change} 珍珠")
                elif change < 0:
                    total_withdraw += abs(change)
                    logs.append(f"✅ {p['role_name']}: 扣除 {abs(change)} 珍珠")
                success += 1
                cur.execute(
                    "INSERT INTO trade_history (trade_date, account_code, role, stock, trade_type, shares, price, total, pearls_after, created_at) "
                    "VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                    (datetime.now().strftime("%Y-%m-%d"), p['account_code'], p['role_name'],
                     f"贝壳兑换(投{p['invest_shells']}/提{p['withdraw_shells']})", "兑换", 0, 0, change, 0,
                     datetime.now()),
                )
            cur.execute("DELETE FROM checkin_items")
        conn.commit()
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()
    return {
        "ok": success, "err": error, "created": created,
        "invest": total_invest, "withdraw": total_withdraw, "logs": logs,
    }


# ==================== 统计 / 图表 ====================
def stats():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT COUNT(*) n FROM accounts")
            n_acc = cur.fetchone()['n']
            cur.execute("SELECT COUNT(*) n FROM stocks")
            n_stock = cur.fetchone()['n']
            cur.execute("SELECT COUNT(*) n FROM daily_trades")
            n_trade = cur.fetchone()['n']
            cur.execute(
                "SELECT a.account_code, a.pearls, h.shares, s.current_price "
                "FROM accounts a LEFT JOIN holdings h ON h.account_code=a.account_code "
                "LEFT JOIN stocks s ON s.code=h.stock_code"
            )
            total = 0.0
            for r in cur.fetchall():
                total += (r['pearls'] or 0) + (r['shares'] or 0) * (r['current_price'] or 0)
    return {"accounts": n_acc, "stocks": n_stock, "trades": n_trade, "assets": total}


def get_stock_data_for_chart(code, days=6):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute(
                "SELECT price_date, price FROM stock_prices WHERE stock_code=%s ORDER BY price_date",
                (code,),
            )
            rows = cur.fetchall()
    rows = rows[-days:]
    return (
        [r['price_date'].strftime("%Y-%m-%d") for r in rows],
        [r['price'] for r in rows],
    )


def get_all_chart_data(days=6):
    stocks = list_stocks()
    out = []
    for s in stocks:
        dates, prices = get_stock_data_for_chart(s['code'], days)
        if len(prices) >= 2:
            out.append({'code': s['code'], 'name': s['name'], 'dates': dates, 'prices': prices})
    return out


# ==================== 导出 / 快照 ====================
def export_excel(template_path=None):
    """导出「总览」+「股票总览」两个 sheet；有模板时保留其他 sheet"""
    stocks = list_stocks()
    accounts = list_accounts()
    all_dates = get_all_dates()

    if template_path and os.path.exists(template_path):
        try:
            wb = load_workbook(template_path)
        except Exception:
            wb = Workbook()
            wb.remove(wb.active)
        # 总览
        if '总览' in wb.sheetnames:
            del wb['总览']
        ws = wb.create_sheet('总览', 0)
        headers = ['账户编码', '珍珠', '用户名', '所属岛屿'] + [s['name'] for s in stocks]
        ws.append(headers)
        for a in accounts:
            row = [a['account_code'], round(a['pearls']), a['username'], a['island']]
            for s in stocks:
                sh = 0
                for h in a['holdings']:
                    if h['stock_code'] == s['code']:
                        sh = h['shares']
                row.append(sh)
            ws.append(row)
        # 编号行
        ws.insert_rows(1)
        ws.cell(row=1, column=1).value = "编号"
        for col in range(1, ws.max_column + 1):
            v = ws.cell(row=2, column=col).value
            if v:
                for s in stocks:
                    if str(v).strip() == s['name']:
                        ws.cell(row=1, column=col).value = s['code']
                        break
        # 股票总览
        if '股票总览' in wb.sheetnames:
            idx = wb.sheetnames.index('股票总览')
            del wb['股票总览']
            ws2 = wb.create_sheet('股票总览', idx)
        else:
            ws2 = wb.create_sheet('股票总览', 1)
        ws2.append(['今日股价'])
        ws2.append(['', '编号'] + [str(s['code']) for s in stocks])
        ws2.append(['', ''] + [s['name'] for s in stocks])
        ws2.append(['日期', ''] + [s['name'] for s in stocks])
        for d in all_dates:
            row = [d, '']
            for s in stocks:
                p = get_stock_price_at_date(s['code'], d)
                row.append(p if p is not None else '')
            ws2.append(row)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = '总览'
        headers = ['账户编码', '珍珠', '用户名', '所属岛屿'] + [s['name'] for s in stocks]
        ws.append(headers)
        for a in accounts:
            row = [a['account_code'], round(a['pearls']), a['username'], a['island']]
            for s in stocks:
                sh = 0
                for h in a['holdings']:
                    if h['stock_code'] == s['code']:
                        sh = h['shares']
                row.append(sh)
            ws.append(row)
        ws2 = wb.create_sheet('股票总览')
        ws2.append(['日期'] + [s['name'] for s in stocks])
        for d in all_dates:
            row = [d]
            for s in stocks:
                p = get_stock_price_at_date(s['code'], d)
                row.append(p if p is not None else '')
            ws2.append(row)

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def snapshot(reason):
    """保存当前全量数据快照（替代桌面版 pickle 备份）"""
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM stocks")
            stocks = cur.fetchall()
            cur.execute("SELECT stock_code, price_date, price FROM stock_prices")
            prices = [{**r, 'price_date': r['price_date'].strftime("%Y-%m-%d")} for r in cur.fetchall()]
            cur.execute("SELECT * FROM accounts")
            accounts = cur.fetchall()
            cur.execute("SELECT * FROM holdings")
            holdings = cur.fetchall()
            cur.execute("SELECT * FROM open_stocks")
            opens = cur.fetchall()
            cur.execute("SELECT * FROM trade_history")
            hist = [{**r, 'trade_date': r['trade_date'].strftime("%Y-%m-%d") if r['trade_date'] else None,
                     'created_at': r['created_at'].strftime("%Y-%m-%d %H:%M:%S") if r['created_at'] else None}
                    for r in cur.fetchall()]
    payload = json.dumps(
        {'stocks': stocks, 'prices': prices, 'accounts': accounts,
         'holdings': holdings, 'open_stocks': opens, 'history': hist},
        ensure_ascii=False, default=str,
    )
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("INSERT INTO snapshots (reason, created_at, payload) VALUES (%s,%s,%s)",
                        (reason, datetime.now(), payload))
            cur.execute("DELETE FROM snapshots WHERE id NOT IN (SELECT id FROM (SELECT id FROM snapshots ORDER BY id DESC LIMIT 20) t)")


def list_snapshots():
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT id, reason, created_at FROM snapshots ORDER BY id DESC LIMIT 20")
            return cur.fetchall()


def restore_snapshot(sid):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT payload FROM snapshots WHERE id=%s", (sid,))
            r = cur.fetchone()
            if not r:
                return False, "快照不存在"
    data = json.loads(r['payload'])
    conn = get_conn()
    try:
        conn.begin()
        with conn.cursor() as cur:
            for t in ['holdings', 'stock_prices', 'stocks', 'accounts', 'open_stocks', 'trade_history']:
                cur.execute(f"DELETE FROM {t}")
            for s in data['stocks']:
                cur.execute("INSERT INTO stocks (code,name,current_price) VALUES (%s,%s,%s)",
                            (s['code'], s['name'], s['current_price']))
            for p in data['prices']:
                cur.execute("INSERT INTO stock_prices (stock_code,price_date,price) VALUES (%s,%s,%s)",
                            (p['stock_code'], p['price_date'], p['price']))
            for a in data['accounts']:
                cur.execute("INSERT INTO accounts (account_code,username,island,pearls) VALUES (%s,%s,%s,%s)",
                            (a['account_code'], a['username'], a['island'], a['pearls']))
            for h in data['holdings']:
                cur.execute("INSERT INTO holdings (account_code,stock_code,shares) VALUES (%s,%s,%s)",
                            (h['account_code'], h['stock_code'], h['shares']))
            for o in data['open_stocks']:
                cur.execute("INSERT INTO open_stocks (stock_code) VALUES (%s)", (o['stock_code'],))
            for h in data['history']:
                cur.execute(
                    "INSERT INTO trade_history (trade_date,account_code,role,stock,trade_type,shares,price,total,pearls_after,created_at) "
                    "VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                    (h['trade_date'], h['account_code'], h['role'], h['stock'], h['trade_type'],
                     h['shares'], h['price'], h['total'], h['pearls_after'], h['created_at']))
        conn.commit()
    except Exception as e:
        conn.rollback()
        return False, f"恢复失败: {e}"
    finally:
        conn.close()
    return True, "已恢复"


def list_history(limit=200):
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT * FROM trade_history ORDER BY id DESC LIMIT %s", (limit,))
            rows = cur.fetchall()
    for r in rows:
        if r['trade_date']:
            r['trade_date'] = r['trade_date'].strftime("%Y-%m-%d")
    return rows
