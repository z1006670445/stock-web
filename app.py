# -*- coding: utf-8 -*-
"""夏日股票交易系统 - Web 版（Flask + MySQL）

由 PyQt5 桌面版「夏日股票交易系统 4.0」移植，业务口径保持一致。
部署：宝塔面板 Python 项目管理器，入口 app:app
"""
import os
from functools import wraps
from datetime import datetime

from flask import (Flask, render_template, request, redirect, url_for, session,
                   jsonify, send_file, flash)
from werkzeug.utils import secure_filename

import service
from db import init_db

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "summer-stock-secret-key")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "admin888")

BASE = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE, "static", "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

try:
    init_db()
except Exception as e:
    print("[WARN] 数据库初始化失败（请检查 MySQL 配置）: %s" % e)


def login_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return wrapper


def setting_get(k, default=None):
    from db import get_conn
    from contextlib import closing
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute("SELECT v FROM settings WHERE k=%s", (k,))
            r = cur.fetchone()
    return r['v'] if r else default


def setting_set(k, v):
    from db import get_conn
    from contextlib import closing
    with closing(get_conn()) as c:
        with c.cursor() as cur:
            cur.execute(
                "INSERT INTO settings (k, v) VALUES (%s,%s) ON DUPLICATE KEY UPDATE v=%s",
                (k, v, v),
            )


def save_upload(file):
    if not file or not file.filename:
        return None
    fn = secure_filename(file.filename)
    if not fn.lower().endswith((".xlsx", ".xls")):
        return None
    path = os.path.join(UPLOAD_DIR, datetime.now().strftime("%Y%m%d%H%M%S_") + fn)
    file.save(path)
    return path


# ==================== 登录 ====================
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if request.form.get("password") == ADMIN_PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("dashboard"))
        return render_template("login.html", error="口令错误")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ==================== 仪表盘 ====================
@app.route("/")
@login_required
def dashboard():
    st = service.stats()
    accounts = service.list_accounts()
    return render_template(
        "dashboard.html",
        stats=st,
        accounts=accounts,
        open_display=service.get_open_stocks_display(),
        open_stocks=service.get_open_stocks(),
    )


@app.route("/open/random", methods=["POST"])
@login_required
def open_random():
    ok, msg, _ = service.randomize_open_stocks()
    service.log(msg, "success" if ok else "error")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/open/clear", methods=["POST"])
@login_required
def open_clear():
    service.clear_open_stocks()
    service.log("🗑️ 已清空开放股票", "info")
    return redirect(request.referrer or url_for("dashboard"))


# ==================== 股票管理 ====================
@app.route("/stocks")
@login_required
def stocks():
    return render_template(
        "stocks.html",
        stocks=service.list_stocks(),
        dates=sorted(service.get_all_dates(), reverse=True),
        today=datetime.now().strftime("%Y-%m-%d"),
        yesterday=(datetime.now() - __import__("datetime").timedelta(days=1)).strftime("%Y-%m-%d"),
    )


@app.route("/stocks/price", methods=["POST"])
@login_required
def stock_price():
    code = int(request.form.get("code"))
    price = float(request.form.get("price"))
    date = request.form.get("date") or None
    ok, msg = service.update_stock_price(code, price, date)
    service.log(msg, "success" if ok else "error")
    return jsonify({"ok": ok, "msg": msg})


@app.route("/stocks/batch", methods=["POST"])
@login_required
def stock_batch():
    text = request.form.get("prices", "").strip()
    date = request.form.get("date")
    prices = []
    for it in text.split():
        try:
            prices.append(float(it))
        except ValueError:
            return jsonify({"ok": False, "msg": f"无法解析: {it}"})
    if not prices:
        return jsonify({"ok": False, "msg": "未输入价格"})
    service.snapshot("批量改价前")
    ok, err, msgs = service.batch_update_prices(prices, date)
    service.log(f"✅ 批量修改完成: 成功 {ok} 只, 失败 {err} 只（日期 {date}）", "success")
    return jsonify({"ok": True, "msg": f"成功 {ok} 只，失败 {err} 只"})


# ==================== 账户管理 ====================
@app.route("/accounts")
@login_required
def accounts():
    kw = request.args.get("kw", "")
    sort = int(request.args.get("sort", 0))
    accs = service.list_accounts(kw, sort)
    sel = request.args.get("sel") or (accs[0]['account_code'] if accs else None)
    detail = service.get_account_summary(sel) if sel else None
    return render_template(
        "accounts.html",
        accounts=accs, kw=kw, sort=sort, sel=sel, detail=detail,
        stocks=service.list_stocks(),
    )


@app.route("/accounts/add", methods=["POST"])
@login_required
def account_add():
    code = request.form.get("account_code", "").strip()
    username = request.form.get("username", "").strip()
    island = request.form.get("island", "").strip()
    pearls = int(request.form.get("pearls", 0) or 0)
    if not (code and username and island):
        flash("请填写完整信息", "error")
        return redirect(url_for("accounts"))
    ok, msg = service.add_account(code, username, island, pearls)
    service.log(("✅ " if ok else "❌ ") + msg, "success" if ok else "error")
    return redirect(url_for("accounts", sel=code))


@app.route("/accounts/update", methods=["POST"])
@login_required
def account_update():
    code = request.form.get("account_code", "").strip()
    ok, msg = service.update_account(
        code,
        request.form.get("username", "").strip(),
        request.form.get("island", "").strip(),
        int(request.form.get("pearls", 0) or 0),
    )
    service.log(("✅ " if ok else "❌ ") + msg, "success" if ok else "error")
    return redirect(url_for("accounts", sel=code))


@app.route("/accounts/delete", methods=["POST"])
@login_required
def account_delete():
    code = request.form.get("account_code", "").strip()
    service.snapshot("删除账户前")
    ok, msg = service.delete_account(code)
    service.log(f"🗑️ 账户 {code} 已删除", "success")
    return redirect(url_for("accounts"))


@app.route("/accounts/pearls", methods=["POST"])
@login_required
def account_pearls():
    code = request.form.get("account_code", "").strip()
    amount = int(request.form.get("amount", 0) or 0)
    op = request.form.get("operation", "增加")
    ok, msg = service.update_pearls(code, amount, op)
    service.log(("✅ " if ok else "❌ ") + f"{code} {op}{amount} → " + msg,
                "success" if ok else "error")
    return redirect(url_for("accounts", sel=code))


@app.route("/accounts/holdings", methods=["POST"])
@login_required
def account_holdings():
    code = request.form.get("account_code", "").strip()
    holdings = {}
    for key, val in request.form.items():
        if key.startswith("sh_"):
            holdings[int(key[3:])] = int(val or 0)
    service.set_holdings(code, holdings)
    service.log(f"✅ 账户 {code} 持仓已修改", "success")
    return redirect(url_for("accounts", sel=code))


@app.route("/accounts/batch-pearls", methods=["POST"])
@login_required
def batch_pearls():
    amount = int(request.form.get("amount", 0) or 0)
    if amount <= 0:
        return redirect(url_for("accounts"))
    service.snapshot("全员加珍珠前")
    n = service.batch_add_pearls(amount)
    service.log(f"✅ 全员加珍珠完成: {n} 个账户各增加 {amount} 珍珠", "success")
    return redirect(url_for("accounts"))


@app.route("/accounts/batch-holdings", methods=["POST"])
@login_required
def batch_holdings():
    stock_code = int(request.form.get("stock_code"))
    shares = int(request.form.get("shares", 0) or 0)
    if shares <= 0:
        return redirect(url_for("accounts"))
    service.snapshot("全员加持仓前")
    n = service.batch_add_holdings(stock_code, shares)
    service.log(f"✅ 全员加持仓完成: {n} 个账户各增加 {shares} 股", "success")
    return redirect(url_for("accounts"))


# ==================== 交易 ====================
@app.route("/trading")
@login_required
def trading():
    return render_template(
        "trading.html",
        trades=service.list_trades(),
        stocks=service.list_stocks(),
        open_stocks=service.get_open_stocks(),
        open_display=service.get_open_stocks_display(),
        preview=None,
    )


@app.route("/trading/add", methods=["POST"])
@login_required
def trade_add():
    role = request.form.get("role_name", "").strip()
    island = request.form.get("island", "").strip()
    ttype = request.form.get("trade_type", service.BUY)
    code = int(request.form.get("stock_code", 0))
    shares = int(request.form.get("shares", 1))
    opens = service.get_open_stocks()
    if not role or not island:
        flash("请输入角色名和岛名", "error")
    elif not opens:
        flash("没有开放的股票，请先点击「随机开放股票」", "error")
    elif code not in opens:
        flash(f"股票 {code} 今日未开放", "error")
    else:
        service.add_trade(role, island, ttype, code, shares)
        service.log(f"✅ 已添加: {role} @ {island} {ttype} {code} {shares}股", "success")
    return redirect(url_for("trading"))


@app.route("/trading/remove/<int:tid>")
@login_required
def trade_remove(tid):
    service.remove_trade(tid)
    return redirect(url_for("trading"))


@app.route("/trading/clear", methods=["POST"])
@login_required
def trade_clear():
    service.clear_trades()
    service.log("🗑️ 已清空交易列表", "info")
    return redirect(url_for("trading"))


@app.route("/trading/import", methods=["POST"])
@login_required
def trade_import():
    path = save_upload(request.files.get("file"))
    if not path:
        flash("请选择 .xlsx/.xls 文件", "error")
        return redirect(url_for("trading"))
    ok, msg = service.import_daily_trades(path)
    service.log(("✅ " if ok else "❌ ") + msg, "success" if ok else "error")
    return redirect(url_for("trading"))


@app.route("/trading/preview")
@login_required
def trade_preview():
    return jsonify(service.preview_trades())


@app.route("/trading/execute", methods=["POST"])
@login_required
def trade_execute():
    service.snapshot("执行交易前")
    res = service.execute_trades()
    for l in res["logs"]:
        service.log(l, "success" if l.startswith("✅") or l.startswith("🆕") else "error")
    service.log(f"✅ 交易完成: 成功 {res['ok']} 笔, 失败 {res['err']} 笔", "success")
    return jsonify(res)


# ==================== 图表 ====================
@app.route("/charts")
@login_required
def charts():
    return render_template("charts.html", stocks=service.list_stocks(),
                           all_data=service.get_all_chart_data(6))


@app.route("/charts/data/<int:code>")
@login_required
def chart_data(code):
    dates, prices = service.get_stock_data_for_chart(code, 6)
    return jsonify({"dates": dates, "prices": prices})


# ==================== 珍珠兑换 ====================
@app.route("/exchange")
@login_required
def exchange():
    return render_template("exchange.html", items=service.list_checkin())


@app.route("/exchange/import", methods=["POST"])
@login_required
def exchange_import():
    path = save_upload(request.files.get("file"))
    if not path:
        flash("请选择 .xlsx/.xls 文件", "error")
        return redirect(url_for("exchange"))
    ok, msg = service.import_checkin(path)
    service.log(("✅ " if ok else "❌ ") + msg, "success" if ok else "error")
    return redirect(url_for("exchange"))


@app.route("/exchange/remove/<int:iid>")
@login_required
def exchange_remove(iid):
    service.remove_checkin(iid)
    return redirect(url_for("exchange"))


@app.route("/exchange/clear", methods=["POST"])
@login_required
def exchange_clear():
    service.clear_checkin()
    service.log("🗑️ 已清空兑换列表", "info")
    return redirect(url_for("exchange"))


@app.route("/exchange/preview")
@login_required
def exchange_preview():
    return jsonify(service.preview_exchange())


@app.route("/exchange/execute", methods=["POST"])
@login_required
def exchange_execute():
    service.snapshot("执行兑换前")
    res = service.execute_exchange()
    for l in res["logs"]:
        service.log(l, "success")
    service.log(f"✅ 兑换完成: 成功 {res['ok']} 条, 失败 {res['err']} 条", "success")
    service.log(f"💰 总充值: {res['invest']} 珍珠, 总扣除: {res['withdraw']} 珍珠", "info")
    if res["created"]:
        service.log(f"🆕 新开户: {res['created']} 个", "info")
    return jsonify(res)


# ==================== 日志 / 历史 ====================
@app.route("/logs")
@login_required
def logs():
    level = request.args.get("level", "全部")
    return render_template("logs.html", logs=service.list_logs(level), level=level,
                           history=service.list_history(100))


@app.route("/logs/clear", methods=["POST"])
@login_required
def logs_clear():
    service.clear_logs()
    return redirect(url_for("logs"))


# ==================== 总览大表（替代桌面版截图） ====================
@app.route("/overview")
@login_required
def overview():
    return render_template(
        "overview.html",
        accounts=service.list_accounts(),
        stocks=service.list_stocks(),
        now=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        stats=service.stats(),
    )


@app.route("/overview/export")
@login_required
def overview_export():
    # 与「💾 数据」页导出保持一致：有主数据模板时按模板导出，保证导出的文件可以再次导入
    base = setting_get("base_file")
    template = os.path.join(UPLOAD_DIR, base) if base else None
    bio = service.export_excel(template)
    return send_file(bio, as_attachment=True,
                     download_name=f"总览_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ==================== 数据导入导出 / 备份 ====================
@app.route("/data", methods=["GET", "POST"])
@login_required
def data_page():
    if request.method == "POST":
        path = save_upload(request.files.get("file"))
        if not path:
            flash("请选择 .xlsx/.xls 文件", "error")
            return redirect(url_for("data_page"))
        service.snapshot("导入主数据前")
        ok1, m1 = service.import_stock_prices_from_excel(path)
        service.log(("✅ " if ok1 else "❌ ") + m1, "success" if ok1 else "error")
        if ok1:
            ok2, m2 = service.import_accounts_from_excel(path)
            service.log(("✅ " if ok2 else "❌ ") + m2, "success" if ok2 else "error")
            setting_set("base_file", os.path.basename(path))
        return redirect(url_for("data_page"))
    return render_template("data.html", base_file=setting_get("base_file"),
                           snapshots=service.list_snapshots())


@app.route("/data/export")
@login_required
def data_export():
    base = setting_get("base_file")
    template = os.path.join(UPLOAD_DIR, base) if base else None
    bio = service.export_excel(template)
    name = f"更新_{base}" if base else f"股票数据_更新_{datetime.now().strftime('%Y%m%d')}.xlsx"
    service.log(f"✅ 已导出数据: {name}", "success")
    return send_file(bio, as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/backup/create", methods=["POST"])
@login_required
def backup_create():
    service.snapshot(request.form.get("reason", "手动备份"))
    service.log("💾 已创建数据快照", "success")
    return redirect(url_for("data_page"))


@app.route("/backup/restore", methods=["POST"])
@login_required
def backup_restore():
    sid = int(request.form.get("snapshot_id", 0))
    service.snapshot("恢复前自动备份")
    ok, msg = service.restore_snapshot(sid)
    service.log(("✅ 已从快照恢复 " if ok else "❌ ") + msg, "success" if ok else "error")
    return redirect(url_for("data_page"))


if __name__ == "__main__":
    # 生产环境（宝塔）：FLASK_DEBUG 不设置即为关闭调试模式
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8000")),
            debug=os.environ.get("FLASK_DEBUG") == "1")
