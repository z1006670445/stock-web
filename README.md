# 夏日股票交易系统 · Web 版（宝塔部署）

由 PyQt5 桌面版「夏日股票交易系统 4.0」移植，业务口径（股价规则、珍珠兑换 1 贝壳 = 10 珍珠、
仅开放股票可交易、单日 1-5 股、账户匹配顺序）与原版保持一致，数据从本地 pickle 改为 MySQL，
技术栈与「贝壳打卡」一致：Flask + pymysql + Bootstrap 5 + ECharts。

## 目录结构

```
stock-web/
  app.py           Flask 路由（登录/仪表盘/股票/账户/交易/图表/兑换/日志/数据）
  service.py       业务逻辑（core.py + gui.py 移植，MySQL 实现）
  db.py            MySQL 连接 + 自动建库建表
  requirements.txt
  templates/       页面模板
  static/          style.css、uploads（上传的 Excel）
  smoke_test.py    本地冒烟测试脚本（可选）
```

## 一、服务器准备（宝塔面板）

1. **数据库**：面板 → 数据库 → 添加数据库
   - 数据库名建议 `stock`，字符集 `utf8mb4`
   - 记下用户名/密码（下一步要用）
   - 表不用手动建，程序启动会自动创建
2. **Python 项目管理器**（软件商店安装，若没有就装一个）：
   - Python 版本 3.8 ~ 3.13 均可
   - 添加 Python 项目（两种任选其一）：
     - **命令行启动（最简单）**：启动命令必须写成 **python 绝对路径 + 入口文件**，例如
       `/www/server/pyporject_evn/PY313/bin/python app.py`
       ⚠️ 只填 `app.py` 不行 —— 宝塔用 `nohup` 执行该框内容，会被当成 shell 脚本逐行解释，
       报 `import: command not found` / `syntax error near unexpected token`。
       环境路径以服务器实际为准，用 `ls /www/server/pyporject_evn/` 确认；
       PY313 的 python 一般在 `/www/server/pyporject_evn/PY313/bin/python`。
       项目端口填 `8000`，并加环境变量 `PORT=8000`（代码读 `PORT`，默认也是 8000，两者保持一致）。
     - **gunicorn 启动**：先 `pip install gunicorn`，启动方式点 gunicorn，入口 `app:app`，端口 `8000`
   - 项目路径：`/www/wwwroot/stock-web`（把本目录上传到这里）
   - 安装依赖包：指向 `/www/wwwroot/stock-web/requirements.txt`

   ⚠️ **依赖安装注意**：`requirements.txt` 里**不带版本号**，让它装最新版。
   宝塔的安装器会把 `pandas>=2.0` 这类写法当成装 `pandas==2.0`，而 pandas 2.0 没有
   Python 3.13 的 wheel，会去下 tar.gz 现场编译 C 扩展，卡住十多分钟还可能失败。
   如果面板里装依赖卡在 "Installing build dependencies"，取消掉，改用终端手动装（能看到进度）：

   ```bash
   /www/server/pyporject_evn/PY313/bin/pip install -i https://mirrors.aliyun.com/pypi/simple/ \
       Flask pymysql pandas openpyxl
   ```

   装完在终端确认一下版本：

   ```bash
   /www/server/pyporject_evn/PY313/bin/pip list | grep -Ei "flask|pandas|pymysql|openpyxl"
   ```

   正常应看到 Flask 3.x、pandas 2.3+/3.x、pymysql 1.1+、openpyxl 3.1+（本机实测 pandas 3.0.6 跑通全流程）。
3. **环境变量**（环境变量选「指定变量」，一行一个）：

| 变量 | 说明 | 示例 |
|---|---|---|
| `MYSQL_HOST` | MySQL 地址 | `127.0.0.1` |
| `MYSQL_PORT` | 端口 | `3306` |
| `MYSQL_USER` | 用户名 | `stock` |
| `MYSQL_PASSWORD` | 密码 | `******` |
| `MYSQL_DATABASE` | 库名 | `stock` |
| `ADMIN_PASSWORD` | 后台口令（**务必改**） | `你的口令` |
| `SECRET_KEY` | session 密钥（建议随机串） | `随便一串长字符` |
| `PORT` | 监听端口，要和项目端口一致 | `8000` |

   不设也能跑，默认：库名 `stock`、用户 `root`、口令 `admin888`（**上线前必须改**）、端口 `8000`。

4. **放行端口**：面板安全 → 放行 `8000`；云服务器厂商安全组也要放行。
   启动后先在服务器终端自检：`curl -I http://127.0.0.1:8000`，返回 `302`（跳登录）或 `200` 即正常。
5. **域名访问（可选）**：网站 → 反向代理 → 目标 URL `http://127.0.0.1:8000`；
   或直接在站点设置里用 Nginx 反代。建议加 SSL。

## 二、首次使用流程

1. 打开 `http://服务器IP:8000` → 输入管理员口令
2. **💾 数据** → 上传原来的股票总表（含「股票总览」「总览」两个 sheet）→ 导入
   - 导入会覆盖现有股票与账户，执行前自动留快照
3. **📊 仪表盘** → 🎲 随机开放股票（6 只）
4. **💱 交易** → 导入每日交易 Excel（sheet「每日交易（输入表）」）→ 预览 → 执行
5. **📈 股票管理** → 改当日/历史价格（单只或批量粘贴）
6. **💎 珍珠兑换** → 导入打卡明细（sheet「打卡明细」）→ 预览 → 执行
7. **📊 仪表盘 / 📸 总览大表** → 查看或导出

## 三、Excel 格式要求（与原桌面版完全一致）

| 用途 | Sheet | 关键列 |
|---|---|---|
| 主数据（股价） | `股票总览` | 第 2 行编号、第 3 行股票名、第 4 行含「日期」表头，第 5 行起为日期 + 价格 |
| 主数据（账户） | `总览` | 第 1 行编号，第 2 行表头：账户编码 / 珍珠 / 用户名 / 所属岛屿 / 各股票名（持仓列） |
| 每日交易 | `每日交易（输入表）` | 角色名 / 岛名 / 交易形式 / 交易编号 / 交易数量 / 账户编码 / 提交时间 |
| 兑换数据 | `打卡明细` | 角色名 / 岛名 / 提交时间 / 投入贝壳数量（若非此项填0）/ 提取贝壳数量（若非此项填0） |

导入每日交易 / 兑换数据会**替换**当前列表；兑换执行成功后自动清空列表。

## 四、与桌面版的差异（必须知道）

| 桌面版 | Web 版 | 说明 |
|---|---|---|
| 📸 导出总览截图（复制到剪贴板） | 📸 总览大表页面（浏览器/系统截图）+ 导出 Excel + 打印 PDF | 网页无法直接写剪贴板图片，用整页截图替代，排版与原截图一致 |
| pickle 文件备份 + 恢复 | MySQL 快照（自动保留最近 20 份） | 执行交易/兑换/批量改价/全员加珍珠前自动建快照，💾 数据页一键回滚 |
| 本地 Excel 文件读写 | 上传 / 下载 Excel | 主数据表上传后作为导出模板保存在服务器，导出时保留其他 sheet |
| 单机单人 | 多人浏览器访问 | 口令保护；交易执行走数据库事务 + 行锁，避免并发写坏数据 |

## 五、常用维护

- 改口令：改环境变量 `ADMIN_PASSWORD` 后重启项目
- 看日志：项目管理器 → 项目日志；业务操作日志在站内「📋 日志」页
- 备份数据库：宝塔 → 数据库 → 备份（快照只是应用级回滚，不能替代数据库备份）
- 清空重来：💾 数据页 → 建快照 → 重新导入主数据
