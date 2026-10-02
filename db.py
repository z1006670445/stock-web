# -*- coding: utf-8 -*-
"""MySQL 连接与建表"""
import os
import pymysql

MYSQL_HOST = os.environ.get("MYSQL_HOST", "127.0.0.1")
MYSQL_PORT = int(os.environ.get("MYSQL_PORT", "3306"))
MYSQL_USER = os.environ.get("MYSQL_USER", "root")
MYSQL_PASSWORD = os.environ.get("MYSQL_PASSWORD", "")
MYSQL_DATABASE = os.environ.get("MYSQL_DATABASE", "stock")
MYSQL_CHARSET = os.environ.get("MYSQL_CHARSET", "utf8mb4")


def get_conn():
    return pymysql.connect(
        host=MYSQL_HOST,
        port=MYSQL_PORT,
        user=MYSQL_USER,
        password=MYSQL_PASSWORD,
        database=MYSQL_DATABASE,
        charset=MYSQL_CHARSET,
        autocommit=True,
        cursorclass=pymysql.cursors.DictCursor,
    )


SCHEMA = """
CREATE TABLE IF NOT EXISTS stocks (
    code INT NOT NULL PRIMARY KEY,
    name VARCHAR(128) NOT NULL,
    current_price DOUBLE NOT NULL DEFAULT 0
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS stock_prices (
    stock_code INT NOT NULL,
    price_date DATE NOT NULL,
    price DOUBLE NOT NULL,
    PRIMARY KEY (stock_code, price_date)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS accounts (
    account_code VARCHAR(64) NOT NULL PRIMARY KEY,
    username VARCHAR(128) NOT NULL DEFAULT '',
    island VARCHAR(128) NOT NULL DEFAULT '',
    pearls DOUBLE NOT NULL DEFAULT 0
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS holdings (
    account_code VARCHAR(64) NOT NULL,
    stock_code INT NOT NULL,
    shares INT NOT NULL DEFAULT 0,
    PRIMARY KEY (account_code, stock_code)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS daily_trades (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    role_name VARCHAR(128) NOT NULL DEFAULT '',
    island VARCHAR(128) NOT NULL DEFAULT '',
    trade_type VARCHAR(16) NOT NULL DEFAULT '买进',
    stock_code INT NOT NULL DEFAULT 0,
    shares INT NOT NULL DEFAULT 0,
    trade_date DATE,
    account_code VARCHAR(64) NOT NULL DEFAULT ''
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS trade_history (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    trade_date DATE,
    account_code VARCHAR(64) NOT NULL DEFAULT '',
    role VARCHAR(128) NOT NULL DEFAULT '',
    stock VARCHAR(128) NOT NULL DEFAULT '',
    trade_type VARCHAR(16) NOT NULL DEFAULT '',
    shares INT NOT NULL DEFAULT 0,
    price DOUBLE NOT NULL DEFAULT 0,
    total DOUBLE NOT NULL DEFAULT 0,
    pearls_after DOUBLE NOT NULL DEFAULT 0,
    created_at DATETIME
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS open_stocks (
    stock_code INT NOT NULL PRIMARY KEY
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS checkin_items (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    role_name VARCHAR(128) NOT NULL DEFAULT '',
    island VARCHAR(128) NOT NULL DEFAULT '',
    invest INT NOT NULL DEFAULT 0,
    withdraw INT NOT NULL DEFAULT 0,
    submit_time VARCHAR(64) NOT NULL DEFAULT '',
    created_at DATETIME
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS snapshots (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    reason VARCHAR(128) NOT NULL DEFAULT '',
    created_at DATETIME,
    payload LONGTEXT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS logs (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    ts DATETIME,
    level VARCHAR(16) NOT NULL DEFAULT 'info',
    message TEXT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS settings (
    k VARCHAR(64) NOT NULL PRIMARY KEY,
    v TEXT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
"""


def init_db():
    """建库（不存在则创建）+ 建表"""
    root = pymysql.connect(
        host=MYSQL_HOST,
        port=MYSQL_PORT,
        user=MYSQL_USER,
        password=MYSQL_PASSWORD,
        charset=MYSQL_CHARSET,
    )
    try:
        with root.cursor() as cur:
            cur.execute(
                "CREATE DATABASE IF NOT EXISTS `%s` DEFAULT CHARACTER SET utf8mb4" % MYSQL_DATABASE
            )
    finally:
        root.close()

    conn = get_conn()
    try:
        with conn.cursor() as cur:
            for stmt in [s.strip() for s in SCHEMA.split(";") if s.strip()]:
                cur.execute(stmt)
    finally:
        conn.close()
