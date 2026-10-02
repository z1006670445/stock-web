# -*- coding: utf-8 -*-
"""不连数据库的静态检查：Python 语法 + Jinja 模板编译 + 路由注册"""
import os
import sys
import py_compile

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

ok = True

print("== Python 语法 ==")
for f in ["app.py", "db.py", "service.py"]:
    p = os.path.join(BASE, f)
    try:
        py_compile.compile(p, doraise=True)
        print(f"  [OK] {f}")
    except Exception as e:
        ok = False
        print(f"  [FAIL] {f}: {e}")

print("== Jinja 模板编译 ==")
import app as A  # noqa: E402
for f in sorted(os.listdir(os.path.join(BASE, "templates"))):
    try:
        A.app.jinja_env.get_template(f)
        print(f"  [OK] {f}")
    except Exception as e:
        ok = False
        print(f"  [FAIL] {f}: {e}")

print("== 路由注册 ==")
rules = sorted({r.endpoint for r in A.app.url_map.iter_rules()})
print("  " + ", ".join(rules))
need = ["login", "logout", "dashboard", "stocks", "accounts", "trading", "charts",
        "exchange", "logs", "overview", "data_page", "data_export",
        "trade_preview", "trade_execute", "exchange_preview", "exchange_execute",
        "backup_create", "backup_restore"]
missing = [n for n in need if n not in rules]
if missing:
    ok = False
    print("  [FAIL] 缺少路由: " + ", ".join(missing))
else:
    print("  [OK] 关键路由齐全")

sys.exit(0 if ok else 1)
