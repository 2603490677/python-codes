import json
import logging
import os
import queue
import re
import socket
import sqlite3
import sys
import time
import datetime
import threading
import traceback
from logging.handlers import QueueHandler, QueueListener
from typing import Any, Dict, List, Optional, Tuple
import netifaces as ni
import requests
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from werkzeug.serving import WSGIRequestHandler

# 初始化Flask应用
app = Flask(__name__)


# ==================== 常量定义 ====================
class AppConstants:
    """应用常量类，集中管理所有常量"""

    # 年龄性别分类（8种）
    AGE_GENDER_TYPES = [
        "老年男性", "中年男性", "青年男性", "幼年男性",
        "幼年女性", "青年女性", "中年女性", "老年女性"
    ]

    # 全部性格特征（18种）
    CHARACTER_TRAITS = [
        "热心", "活泼", "张扬", "宽厚", "稳重",
        "直率", "温婉", "内敛", "孤僻", "狂傲",
        "尖酸", "穷凶", "刻薄", "冷血", "残酷",
        "幽蛰", "阴鸷", "恶毒"
    ]

    # 正面性格特征（9种）
    POSITIVE_TRAITS = [
        "热心", "活泼", "张扬", "宽厚", "稳重",
        "直率", "温婉", "内敛", "孤僻"
    ]

    # 负面性格特征（9种）
    NEGATIVE_TRAITS = [
        "狂傲", "尖酸", "穷凶", "刻薄", "冷血",
        "残酷", "幽蛰", "阴鸷", "恶毒"
    ]

    # 数据库表名常量
    PROMPT_RECORDS_TABLE = "提示词备案表"
    ERROR_TEXTS_TABLE = "错误文案备案表"

    # API端点常量
    API_PING = "/api/ping"
    API_GENERATE = "/api/generate_content"
    API_BATCH_GENERATE = "/api/batch_generate"
    API_TEXTS = "/api/texts"
    API_TEXTS_BY_TABLE = "/api/texts_by_table"
    API_REVIEW = "/api/review"
    API_UPDATE = "/api/update"
    API_MOVE = "/api/move"
    API_BALANCE = "/api/balance"
    API_BALANCE_RESET = "/api/balance/reset"
    API_CREATE_PROMPT_RECORD = "/api/create_prompt_record"
    API_SET_API_KEY = "/api/set_api_key"
    API_KEY_STATUS = "/api/api_key_status"
    API_BATCH_IDS = "/api/batch_ids"
    API_BATCH_NAMES = "/api/batch_names"
    AI_RESPONSE_DIR = "ai_response_content"
    # 内容保存目录常量
    FRONTEND_CONTENT_DIR = "frontend_content"
    GENERATED_CONTENT_DIR = "generated_content"
    # 添加AI内容保存目录
    AI_CONTENT_DIR = "ai_sent_content"
    # 添加程序审查黑名单
    CONTENT_BLACKLIST = ["性格", "年龄性别", "文案类型", "具体文案"]


# ==================== 配置初始化 ====================
def get_local_ip() -> str:
    """获取本机IP地址（排除回环地址）"""
    try:
        interfaces = ni.interfaces()
        for interface in interfaces:
            if interface.startswith('lo'):
                continue
            addresses = ni.ifaddresses(interface)
            if ni.AF_INET in addresses:
                for link in addresses[ni.AF_INET]:
                    ip = link.get('addr')
                    if ip and not ip.startswith('127.'):
                        return ip
        return "127.0.0.1"
    except Exception:
        return "127.0.0.1"


# 获取本机IP用于CORS配置
local_ip = get_local_ip()

# 跨域资源共享(CORS)配置
CORS(app, resources={
    r"/*": {
        "origins": [
            f"http://{local_ip}:5000",
            "http://localhost:*",
            "http://192.168.*.*",
            "http://10.*.*.*"
        ],
        "supports_credentials": True
    }
})

# ==================== 日志配置 ====================
# 创建日志队列
log_queue = queue.Queue()
queue_handler = QueueHandler(log_queue)
logger = logging.getLogger("Server")
logger.setLevel(logging.INFO)
logger.addHandler(queue_handler)
logger.setLevel(logging.DEBUG)


class ColoredFormatter(logging.Formatter):
    """带颜色的日志格式化器"""

    COLORS = {
        'DEBUG': '\033[94m',
        'INFO': '\033[37m',
        'SUCCESS': '\033[92m',
        'WARNING': '\033[91m',
        'ERROR': '\033[91m',
        'CRITICAL': '\033[91m'
    }
    RESET = '\033[0m'

    def format(self, record):
        """格式化日志记录并添加颜色"""
        log_message = super().format(record)
        if "成功" in log_message or "完成" in log_message or "开放" in log_message:
            color = self.COLORS.get('SUCCESS', '')
        else:
            color = self.COLORS.get(record.levelname, '')
        return f"{color}{log_message}{self.RESET}"


# 控制台日志处理器（带颜色）
console_handler = logging.StreamHandler()
console_handler.setFormatter(ColoredFormatter(
    '%(asctime)s - %(levelname)s - [%(filename)s:%(lineno)d] - %(message)s'
))

# 文件日志处理器
file_handler = logging.FileHandler("server.log")
file_handler.setFormatter(logging.Formatter(
    '%(asctime)s - %(levelname)s - [%(filename)s:%(lineno)d] - %(message)s'
))

# 启动日志队列监听器
queue_listener = QueueListener(log_queue, console_handler, file_handler)
queue_listener.start()

# ==================== 数据库配置 ====================
# 数据库文件路径
DB_DIR = os.path.dirname(os.path.abspath(__file__))
WIP_DB_PATH = os.path.join(DB_DIR, "运行中数据库.db")
FINAL_DB_PATH = os.path.join(DB_DIR, "最终成品数据库.db")

# 数据库连接池
_wip_db_pool = queue.Queue(maxsize=20)
_final_db_pool = queue.Queue(maxsize=20)

# API配置
API_URL = "https://api.deepseek.com/v1/chat/completions"
API_KEY_FILE = os.path.join(DB_DIR, "api_key.txt")
current_api_key = None
api_key_lock = threading.RLock()


# ==================== 数据库工具函数 ====================
def init_db_pool():
    """初始化数据库连接池"""
    logger.info("初始化数据库连接池...")

    for _ in range(10):
        try:
            conn = sqlite3.connect(
                WIP_DB_PATH,
                timeout=30,
                check_same_thread=False,
                isolation_level=None
            )
            conn.execute("PRAGMA journal_mode = WAL;")
            conn.execute("PRAGMA synchronous = NORMAL;")
            conn.execute("PRAGMA cache_size = -10000;")
            conn.execute("PRAGMA busy_timeout = 30000;")
            _wip_db_pool.put(conn)
        except sqlite3.Error as e:
            logger.error(f"创建wip数据库连接失败: {str(e)}")

    for _ in range(10):
        try:
            conn = sqlite3.connect(
                FINAL_DB_PATH,
                timeout=30,
                check_same_thread=False,
                isolation_level=None
            )
            conn.execute("PRAGMA journal_mode = WAL;")
            conn.execute("PRAGMA synchronous = NORMAL;")
            conn.execute("PRAGMA cache_size = -10000;")
            conn.execute("PRAGMA busy_timeout = 30000;")
            _final_db_pool.put(conn)
        except sqlite3.Error as e:
            logger.error(f"创建final数据库连接失败: {str(e)}")


def get_db_connection(db_type: str) -> sqlite3.Connection:
    """
    从连接池获取数据库连接（带健康检查）
    """
    try:
        pool = _wip_db_pool if db_type == "wip" else _final_db_pool
        max_retries = 3
        retry_count = 0

        while retry_count < max_retries:
            try:
                if not pool.empty():
                    conn = pool.get_nowait()
                    try:
                        conn.execute("SELECT 1")
                        return conn
                    except (sqlite3.ProgrammingError, sqlite3.Error):
                        try:
                            conn.close()
                        except Exception:
                            pass
                        continue

                db_path = WIP_DB_PATH if db_type == "wip" else FINAL_DB_PATH
                conn = sqlite3.connect(
                    db_path,
                    timeout=30,
                    check_same_thread=False,
                    isolation_level=None
                )
                conn.execute("PRAGMA journal_mode = WAL;")
                conn.execute("PRAGMA synchronous = NORMAL;")
                conn.execute("PRAGMA cache_size = -10000;")
                conn.execute("PRAGMA busy_timeout = 30000;")
                return conn

            except queue.Empty:
                db_path = WIP_DB_PATH if db_type == "wip" else FINAL_DB_PATH
                conn = sqlite3.connect(
                    db_path,
                    timeout=30,
                    check_same_thread=False,
                    isolation_level=None
                )
                conn.execute("PRAGMA journal_mode = WAL;")
                conn.execute("PRAGMA synchronous = NORMAL;")
                conn.execute("PRAGMA cache_size = -10000;")
                conn.execute("PRAGMA busy_timeout = 30000;")
                return conn
            except sqlite3.OperationalError as e:
                if "database is locked" in str(e):
                    retry_count += 1
                    logger.warning(f"获取连接时数据库锁定，正在进行第 {retry_count} 次重试...")
                    time.sleep(1 * retry_count)
                    continue
                raise

        raise sqlite3.OperationalError("获取数据库连接失败: 达到最大重试次数")
    except Exception as e:
        logger.error(f"获取数据库连接失败: {str(e)}")
        raise


def release_db_connection(db_type: str, conn: sqlite3.Connection):
    """
    释放数据库连接回连接池
    """
    try:
        if conn:
            conn.rollback()
            pool = _wip_db_pool if db_type == "wip" else _final_db_pool

            if pool.qsize() < pool.maxsize:
                pool.put(conn)
            else:
                conn.close()
    except Exception as e:
        logger.error(f"释放数据库连接失败: {str(e)}")
        try:
            conn.close()
        except Exception:
            pass


def connect_wip_db() -> sqlite3.Connection:
    """获取工作数据库连接"""
    return get_db_connection("wip")


def connect_final_db() -> sqlite3.Connection:
    """获取成品数据库连接"""
    return get_db_connection("final")


# ==================== 余额管理 ====================
class BalanceManager:
    """余额管理单例类"""
    _instance = None
    _lock = threading.Lock()

    def __new__(cls):
        with cls._lock:
            if cls._instance is None:
                cls._instance = super().__new__(cls)
                cls._instance.initial_balance = 100.0
                cls._instance.total_cost = 0.0
                cls._instance.lock = threading.Lock()
        return cls._instance

    def get_balance(self):
        """获取当前余额信息"""
        with self.lock:
            return {
                "initial_balance": self.initial_balance,
                "total_cost": self.total_cost,
                "remaining_balance": self.initial_balance - self.total_cost
            }

    def set_balance(self, amount: float):
        """设置初始余额并重置总消耗"""
        with self.lock:
            self.initial_balance = amount
            self.total_cost = 0.0

    def reset_balance(self):
        """重置总消耗（保留初始余额）"""
        with self.lock:
            self.total_cost = 0.0

    def add_cost(self, cost: float):
        """增加API调用成本"""
        with self.lock:
            self.total_cost += cost


# 初始化余额管理器单例
balance_manager = BalanceManager()


# ==================== 数据库初始化 ====================
def initialize_databases():
    """初始化数据库表结构（如果不存在则创建）"""
    wip_conn = None
    final_conn = None
    try:
        wip_conn = connect_wip_db()
        wip_cursor = wip_conn.cursor()

        # 创建工作数据库表
        wip_cursor.execute('''
                           CREATE TABLE IF NOT EXISTS 合格文案
                           (
                               id
                               INTEGER
                               PRIMARY
                               KEY
                               AUTOINCREMENT,
                               文案内容
                               TEXT
                               NOT
                               NULL,
                               性别年龄要求
                               TEXT
                               NOT
                               NULL,
                               性格要求
                               TEXT
                               NOT
                               NULL,
                               情景要求
                               TEXT
                               NOT
                               NULL,
                               创建时间
                               TIMESTAMP
                               DEFAULT
                               CURRENT_TIMESTAMP,
                               审核状态
                               TEXT
                               DEFAULT
                               '待审核',
                               文案类型
                               TEXT
                               NOT
                               NULL,
                               修改次数
                               INTEGER
                               DEFAULT
                               0,
                               批次ID
                               TEXT
                               DEFAULT
                               '',
                               组名
                               TEXT
                               DEFAULT
                               ''
                           )
                           ''')

        wip_cursor.execute('''
                           CREATE TABLE IF NOT EXISTS 不合格文案
                           (
                               id
                               INTEGER
                               PRIMARY
                               KEY
                               AUTOINCREMENT,
                               文案内容
                               TEXT
                               NOT
                               NULL,
                               性别年龄要求
                               TEXT
                               NOT
                               NULL,
                               性格要求
                               TEXT
                               NOT
                               NULL,
                               情景要求
                               TEXT
                               NOT
                               NULL,
                               创建时间
                               TIMESTAMP
                               DEFAULT
                               CURRENT_TIMESTAMP,
                               审核状态
                               TEXT
                               DEFAULT
                               '程序审核不通过',
                               修改次数
                               INTEGER
                               DEFAULT
                               0,
                               文案类型
                               TEXT
                               NOT
                               NULL,
                               批次ID
                               TEXT
                               DEFAULT
                               '',
                               拒绝原因
                               TEXT
                               DEFAULT
                               '',
                               组名
                               TEXT
                               DEFAULT
                               ''
                           )
                           ''')

        wip_cursor.execute('''
                           CREATE TABLE IF NOT EXISTS 操作日志
                           (
                               操作类型
                               TEXT
                               NOT
                               NULL,
                               操作详情
                               TEXT
                               NOT
                               NULL,
                               操作者
                               TEXT
                               DEFAULT
                               'system',
                               操作时间
                               TIMESTAMP
                               DEFAULT
                               CURRENT_TIMESTAMP,
                               批次ID
                               TEXT
                               DEFAULT
                               ''
                           )
                           ''')

        # 成品数据库表
        final_conn = connect_final_db()
        final_cursor = final_conn.cursor()

        final_cursor.execute('''
                             CREATE TABLE IF NOT EXISTS 能用文案
                             (
                                 id
                                 INTEGER
                                 PRIMARY
                                 KEY
                                 AUTOINCREMENT,
                                 文案内容
                                 TEXT
                                 NOT
                                 NULL,
                                 性别年龄要求
                                 TEXT
                                 NOT
                                 NULL,
                                 性格要求
                                 TEXT
                                 NOT
                                 NULL,
                                 情景要求
                                 TEXT
                                 NOT
                                 NULL,
                                 原始创建时间
                                 TIMESTAMP,
                                 审核通过时间
                                 TIMESTAMP
                                 DEFAULT
                                 CURRENT_TIMESTAMP,
                                 是否微调
                                 BOOLEAN
                                 DEFAULT
                                 0,
                                 文案类型
                                 TEXT
                                 NOT
                                 NULL,
                                 审核状态
                                 TEXT
                                 DEFAULT
                                 '能用',
                                 批次ID
                                 TEXT
                                 DEFAULT
                                 '',
                                 组名
                                 TEXT
                                 DEFAULT
                                 ''
                             )
                             ''')

        final_cursor.execute('''
                             CREATE TABLE IF NOT EXISTS 完美文案
                             (
                                 id
                                 INTEGER
                                 PRIMARY
                                 KEY
                                 AUTOINCREMENT,
                                 文案内容
                                 TEXT
                                 NOT
                                 NULL,
                                 性别年龄要求
                                 TEXT
                                 NOT
                                 NULL,
                                 性格要求
                                 TEXT
                                 NOT
                                 NULL,
                                 情景要求
                                 TEXT
                                 NOT
                                 NULL,
                                 原始创建时间
                                 TIMESTAMP,
                                 审核通过时间
                                 TIMESTAMP
                                 DEFAULT
                                 CURRENT_TIMESTAMP,
                                 是否微调
                                 BOOLEAN
                                 DEFAULT
                                 0,
                                 文案类型
                                 TEXT
                                 NOT
                                 NULL,
                                 审核状态
                                 TEXT
                                 DEFAULT
                                 '完美',
                                 批次ID
                                 TEXT
                                 DEFAULT
                                 '',
                                 组名
                                 TEXT
                                 DEFAULT
                                 ''
                             )
                             ''')

        final_cursor.execute('''
                             CREATE TABLE IF NOT EXISTS 需要微调
                             (
                                 id
                                 INTEGER
                                 PRIMARY
                                 KEY
                                 AUTOINCREMENT,
                                 文案内容
                                 TEXT
                                 NOT
                                 NULL,
                                 性别年龄要求
                                 TEXT
                                 NOT
                                 NULL,
                                 性格要求
                                 TEXT
                                 NOT
                                 NULL,
                                 情景要求
                                 TEXT
                                 NOT
                                 NULL,
                                 原始创建时间
                                 TIMESTAMP,
                                 审核时间
                                 TIMESTAMP
                                 DEFAULT
                                 CURRENT_TIMESTAMP,
                                 是否微调
                                 BOOLEAN
                                 DEFAULT
                                 0,
                                 原始合格文案_id
                                 INTEGER,
                                 文案类型
                                 TEXT
                                 NOT
                                 NULL,
                                 审核状态
                                 TEXT
                                 DEFAULT
                                 '需要微调',
                                 批次ID
                                 TEXT
                                 DEFAULT
                                 '',
                                 拒绝原因
                                 TEXT
                                 DEFAULT
                                 '',
                                 组名
                                 TEXT
                                 DEFAULT
                                 ''
                             )
                             ''')

        final_cursor.execute('''
                             CREATE TABLE IF NOT EXISTS 提示词备案表
                             (
                                 id
                                 INTEGER
                                 PRIMARY
                                 KEY
                                 AUTOINCREMENT,
                                 批次ID
                                 TEXT
                                 NOT
                                 NULL
                                 UNIQUE,
                                 情景描述
                                 TEXT
                                 NOT
                                 NULL,
                                 提示词内容
                                 TEXT
                                 NOT
                                 NULL,
                                 生成数量
                                 INTEGER
                                 NOT
                                 NULL,
                                 创建时间
                                 TIMESTAMP
                                 DEFAULT
                                 CURRENT_TIMESTAMP,
                                 遍历顺序
                                 TEXT
                                 NOT
                                 NULL
                                 DEFAULT
                                 '未知'
                             )
                             ''')

        final_cursor.execute('''
                             CREATE TABLE IF NOT EXISTS 批次名称表
                             (
                                 批次ID
                                 TEXT
                                 PRIMARY
                                 KEY
                                 NOT
                                 NULL,
                                 批次名称
                                 TEXT
                                 NOT
                                 NULL,
                                 创建时间
                                 TIMESTAMP
                                 DEFAULT
                                 CURRENT_TIMESTAMP
                             )
                             ''')

        # 创建索引优化查询性能
        wip_cursor.execute("CREATE INDEX IF NOT EXISTS idx_合格文案_状态 ON 合格文案(审核状态)")
        wip_cursor.execute("CREATE INDEX IF NOT EXISTS idx_不合格文案_状态 ON 不合格文案(审核状态)")
        wip_cursor.execute("CREATE INDEX IF NOT EXISTS idx_合格文案_批次 ON 合格文案(批次ID)")
        wip_cursor.execute("CREATE INDEX IF NOT EXISTS idx_合格文案_组名 ON 合格文案(组名)")
        final_cursor.execute("CREATE INDEX IF NOT EXISTS idx_能用文案_情景 ON 能用文案(情景要求)")
        final_cursor.execute("CREATE INDEX IF NOT EXISTS idx_完美文案_情景 ON 完美文案(情景要求)")
        final_cursor.execute("CREATE INDEX IF NOT EXISTS idx_需要微调_原始ID ON 需要微调(原始合格文案_id)")

        # 提交事务
        wip_conn.commit()
        final_conn.commit()
        logger.info("数据库初始化完成")
    except sqlite3.Error as e:
        logger.error(f"数据库初始化失败: {str(e)}")
    except Exception as e:
        logger.error(f"数据库初始化发生意外错误: {str(e)}")
    finally:
        if wip_conn:
            release_db_connection("wip", wip_conn)
        if final_conn:
            release_db_connection("final", final_conn)


def initialize_content_directories():
    """初始化内容保存目录"""
    os.makedirs(AppConstants.FRONTEND_CONTENT_DIR, exist_ok=True)
    os.makedirs(AppConstants.GENERATED_CONTENT_DIR, exist_ok=True)
    os.makedirs(AppConstants.AI_CONTENT_DIR, exist_ok=True)
    os.makedirs(AppConstants.AI_RESPONSE_DIR, exist_ok=True)  # 新增AI返回内容目录
    logger.info("内容保存目录初始化完成")


# ==================== 内容保存函数 ====================
def save_frontend_content(batch_id: str, content: Dict):
    """保存前端原版内容到TXT文件"""
    try:
        filename = f"前端原版内容_{batch_id}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        filepath = os.path.join(AppConstants.FRONTEND_CONTENT_DIR, filename)

        with open(filepath, 'w', encoding='utf-8') as f:
            f.write("=== 前端原版内容 ===\n")
            f.write(f"批次ID: {batch_id}\n")
            f.write(f"保存时间: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 50 + "\n\n")
            f.write(json.dumps(content, ensure_ascii=False, indent=2))

        logger.info(f"前端原版内容已保存: {filename}")
        return True
    except Exception as e:
        logger.error(f"保存前端原版内容失败: {str(e)}")
        return False


def save_generated_content(batch_id: str, content: List[Dict]):
    """保存生成原版内容到TXT文件"""
    try:
        filename = f"生成原版内容_{batch_id}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        filepath = os.path.join(AppConstants.GENERATED_CONTENT_DIR, filename)

        with open(filepath, 'w', encoding='utf-8') as f:
            f.write("=== 生成原版内容 ===\n")
            f.write(f"批次ID: {batch_id}\n")
            f.write(f"保存时间: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"内容条数: {len(content)}\n")
            f.write("=" * 50 + "\n\n")

            for i, item in enumerate(content, 1):
                f.write(f"--- 第 {i} 条 ---\n")
                f.write(json.dumps(item, ensure_ascii=False, indent=2))
                f.write("\n\n")

        logger.info(f"生成原版内容已保存: {filename}")
        return True
    except Exception as e:
        logger.error(f"保存生成原版内容失败: {str(e)}")
        return False


# 添加保存发送给AI内容的函数
def save_ai_sent_content(batch_id: str, content: Dict, request_id: str = ""):
    """保存发送给AI的内容到TXT文件"""
    try:
        # 生成唯一文件名，包含批次ID、请求ID和时间戳
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"发送给AI的内容_{batch_id}_{request_id}_{timestamp}.txt"
        filepath = os.path.join(AppConstants.AI_CONTENT_DIR, filename)

        with open(filepath, 'w', encoding='utf-8') as f:
            f.write("=== 发送给DeepSeek AI的内容 ===\n")
            f.write(f"批次ID: {batch_id}\n")
            f.write(f"请求ID: {request_id or 'N/A'}\n")
            f.write(f"发送时间: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 50 + "\n\n")
            f.write(json.dumps(content, ensure_ascii=False, indent=2))

        logger.info(f"发送给AI的内容已保存: {filename}")
        return True
    except Exception as e:
        logger.error(f"保存发送给AI的内容失败: {str(e)}")
        return False


# 添加保存AI返回内容的函数
def save_ai_response_content(batch_id: str, response: Dict, request_id: str = ""):
    """保存Deepseek AI返回的原始内容到TXT文件"""
    try:
        # 生成唯一文件名，包含批次ID、请求ID和时间戳
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"AI返回的内容_{batch_id}_{request_id}_{timestamp}.txt"
        filepath = os.path.join(AppConstants.AI_RESPONSE_DIR, filename)

        with open(filepath, 'w', encoding='utf-8') as f:
            f.write("=== DeepSeek AI返回的原始内容 ===\n")
            f.write(f"批次ID: {batch_id}\n")
            f.write(f"请求ID: {request_id or 'N/A'}\n")
            f.write(f"接收时间: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"状态码: {response.get('status_code', 'N/A')}\n")
            f.write("=" * 50 + "\n\n")
            f.write(json.dumps(response, ensure_ascii=False, indent=2))

        logger.info(f"AI返回的内容已保存: {filename}")
        return True
    except Exception as e:
        logger.error(f"保存AI返回的内容失败: {str(e)}")
        return False


# ==================== API密钥管理 ====================
def load_api_key() -> bool:
    """从文件加载API密钥"""
    global current_api_key
    try:
        if os.path.exists(API_KEY_FILE):
            with open(API_KEY_FILE, 'r') as f:
                key = f.read().strip()
                if key:
                    current_api_key = key
                    logger.info("API密钥已从文件加载")
                    return True
        return False
    except Exception as e:
        logger.error(f"加载API密钥失败: {str(e)}")
        return False


def save_api_key(api_key: str) -> bool:
    """保存API密钥到文件"""
    global current_api_key
    try:
        with open(API_KEY_FILE, 'w') as f:
            f.write(api_key)
        current_api_key = api_key
        logger.info("API密钥已保存到文件")
        return True
    except Exception as e:
        logger.error(f"保存API密钥失败: {str(e)}")
        return False


def is_valid_api_key(api_key: str) -> bool:
    """验证API密钥格式是否有效"""
    return api_key.startswith("sk-") and len(api_key) > 30


# ==================== 核心业务逻辑 ====================
def log_operation(op_type: str, details: Any, operator: str = "system"):
    """记录操作日志到数据库"""
    conn = None
    try:
        conn = connect_wip_db()
        cursor = conn.cursor()
        cursor.execute("""
                       INSERT INTO 操作日志 (操作类型, 操作详情, 操作者)
                       VALUES (?, ?, ?)
                       """, (op_type, json.dumps(details), operator))
        conn.commit()
        logger.info(f"记录操作日志: {op_type} - {details}")
    except Exception as e:
        logger.error(f"记录操作日志失败: {str(e)}")
    finally:
        if conn:
            release_db_connection("wip", conn)


def save_to_wip_db(content: str, age_group: str, character_type: str,
                   scene: str, prompt_type: str, status: str = "待审核",
                   batch_id: str = "", group_name: str = "") -> int:
    """保存文案到工作数据库"""
    conn = None
    try:
        conn = connect_wip_db()
        cursor = conn.cursor()
        table_name = "合格文案" if status == "待审核" else "不合格文案"

        cursor.execute(f"""
            INSERT INTO {table_name} (
                文案内容, 性别年龄要求, 性格要求, 情景要求, 
                文案类型, 审核状态, 批次ID, 组名
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (content, age_group, character_type, scene, prompt_type, status, batch_id, group_name))

        text_id = cursor.lastrowid
        conn.commit()
        logger.info(f"文案已存入{table_name}，ID: {text_id}")
        return text_id
    except sqlite3.Error as e:
        logger.error(f"保存到工作中数据库失败: {str(e)}")
        return -1
    except Exception as e:
        logger.error(f"保存到工作中数据库发生意外错误: {str(e)}")
        return -1
    finally:
        if conn:
            release_db_connection("wip", conn)


def batch_save_to_wip_db(records: List[Tuple]) -> Tuple[bool, int]:
    """批量保存文案到工作数据库，返回成功状态和保存的记录数"""
    if not records:
        return True, 0

    conn = None
    saved_count = 0
    try:
        conn = connect_wip_db()
        cursor = conn.cursor()

        # 分离合格和不合格记录
        valid_records = [r for r in records if r[5] == "待审核"]
        invalid_records = [r for r in records if r[5] != "待审核"]

        # 批量插入合格记录
        if valid_records:
            # 只取前8个字段（去掉拒绝原因）
            valid_records_clean = [r[:8] for r in valid_records]
            cursor.executemany("""
                               INSERT INTO 合格文案 (文案内容, 性别年龄要求, 性格要求, 情景要求,
                                                     文案类型, 审核状态, 批次ID, 组名)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                               """, valid_records_clean)
            saved_count += len(valid_records)

        # 批量插入不合格记录
        if invalid_records:
            # 取所有9个字段（包含拒绝原因）
            cursor.executemany("""
                               INSERT INTO 不合格文案 (文案内容, 性别年龄要求, 性格要求, 情景要求,
                                                       文案类型, 审核状态, 批次ID, 组名, 拒绝原因)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                               """, invalid_records)
            saved_count += len(invalid_records)

        conn.commit()
        logger.info(f"批量保存 {len(valid_records)} 条合格文案和 {len(invalid_records)} 条不合格文案")
        return True, saved_count
    except sqlite3.Error as e:
        logger.error(f"批量保存失败: {str(e)}")
        if conn:
            conn.rollback()
        return False, 0
    except Exception as e:
        logger.error(f"批量保存发生意外错误: {str(e)}")
        if conn:
            conn.rollback()
        return False, 0
    finally:
        if conn:
            release_db_connection("wip", conn)


def human_review(text_id: int, decision: str, adjusted_content: str = "", reject_reason: str = "") -> bool:
    """人工审核文案"""
    wip_conn = None
    final_conn = None
    try:
        wip_conn = connect_wip_db()
        cursor_wip = wip_conn.cursor()

        # 查询待审核文案
        cursor_wip.execute("SELECT * FROM 合格文案 WHERE id=?", (text_id,))
        text_data = cursor_wip.fetchone()

        if not text_data:
            logger.warning(f"文案 {text_id} 不存在")
            return False

        # 获取列名
        columns = [col[0] for col in cursor_wip.description]
        text_dict = dict(zip(columns, text_data))
        batch_id = text_dict.get('批次ID', '')
        group_name = text_dict.get('组名', '')

        # 根据审核决定处理
        if decision in ["usable", "perfect", "adjust"]:
            final_conn = connect_final_db()
            cursor_final = final_conn.cursor()

            # 目标表映射
            table_name = {
                "usable": "能用文案",
                "perfect": "完美文案",
                "adjust": "需要微调"
            }[decision]

            if table_name == "需要微调":
                cursor_final.execute(f"""
                    INSERT INTO {table_name} (
                        文案内容, 性别年龄要求, 性格要求, 情景要求, 
                        原始创建时间, 审核时间, 是否微调, 文案类型, 原始合格文案_id, 审核状态, 批次ID, 组名
                    ) VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP, ?, ?, ?, ?, ?, ?)
                """, (
                    adjusted_content or text_dict['文案内容'],
                    text_dict['性别年龄要求'], text_dict['性格要求'], text_dict['情景要求'],
                    text_dict['创建时间'],
                    1 if adjusted_content else 0,
                    text_dict['文案类型'],
                    text_id,
                    "需要微调",
                    batch_id,
                    group_name
                ))
            else:
                cursor_final.execute(f"""
                    INSERT INTO {table_name} (
                        文案内容, 性别年龄要求, 性格要求, 情景要求, 
                        原始创建时间, 审核通过时间, 是否微调, 文案类型, 审核状态, 批次ID, 组名
                    ) VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP, ?, ?, ?, ?, ?)
                """, (
                    adjusted_content or text_dict['文案内容'],
                    text_dict['性别年龄要求'], text_dict['性格要求'], text_dict['情景要求'],
                    text_dict['创建时间'],
                    1 if adjusted_content else 0,
                    text_dict['文案类型'],
                    "能用" if table_name == "能用文案" else "完美",
                    batch_id,
                    group_name
                ))

            # 从合格文案表中移除
            cursor_wip.execute("DELETE FROM 合格文案 WHERE id=?", (text_id,))
            logger.info(f"文案 {text_id} 已转移到{table_name}表")

            if final_conn:
                final_conn.commit()

        elif decision == "reject":
            cursor_wip.execute("""
                               INSERT INTO 不合格文案 (文案内容, 性别年龄要求, 性格要求, 情景要求,
                                                       审核状态, 修改次数, 文案类型, 批次ID, 拒绝原因, 组名)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                               """, (
                                   text_dict['文案内容'], text_dict['性别年龄要求'], text_dict['性格要求'],
                                   text_dict['情景要求'],
                                   f'人工拒绝: {reject_reason}' if reject_reason else '人工拒绝',
                                   text_dict.get('修改次数', 0),
                                   text_dict['文案类型'],
                                   batch_id,
                                   reject_reason,
                                   group_name
                               ))
            cursor_wip.execute("DELETE FROM 合格文案 WHERE id=?", (text_id,))
            logger.info(f"文案 {text_id} 移动到不合格文案表")

        wip_conn.commit()
        return True
    except sqlite3.Error as e:
        logger.error(f"人工审核操作失败: {str(e)}")
        return False
    except Exception as e:
        logger.error(f"人工审核操作发生意外错误: {str(e)}")
        return False
    finally:
        if wip_conn:
            release_db_connection("wip", wip_conn)
        if final_conn:
            release_db_connection("final", final_conn)


# ==================== 核心优化点 ====================
def get_texts_by_table(table_name: str, page: int = 1, page_size: int = 10,
                       search: Optional[str] = None, status: Optional[str] = None,
                       group_id: Optional[str] = None) -> Dict:
    """根据表名获取文案（支持分页、搜索、状态筛选和组ID筛选）"""
    conn = None
    try:
        if table_name in ["合格文案", "不合格文案"]:
            conn = connect_wip_db()
        elif table_name in ["能用文案", "完美文案", "需要微调"]:
            conn = connect_final_db()
        else:
            return {"error": "无效的表名", "data": [], "total": 0, "page": page, "page_size": page_size}

        cursor = conn.cursor()

        # 构建查询条件
        conditions = []
        params = []

        if status and status != "全部":
            conditions.append("审核状态 = ?")
            params.append(status)

        if search:
            conditions.append("文案内容 LIKE ?")
            params.append(f"%{search}%")

        if group_id:
            conditions.append("批次ID = ?")
            params.append(group_id)

        where_clause = " AND ".join(conditions) if conditions else "1=1"

        # 获取总数
        count_query = f"SELECT COUNT(*) FROM {table_name} WHERE {where_clause}"
        cursor.execute(count_query, params)
        total = cursor.fetchone()[0]

        # 计算分页偏移量
        offset = (page - 1) * page_size
        params.extend([page_size, offset])

        # 在 API后端实验.py 的 get_texts_by_table 函数中修改排序逻辑
        if table_name == "合格文案":
            order_clause = """
                ORDER BY 
                    性别年龄要求,
                    性格要求,
                    CASE 文案类型
                        WHEN '旁白' THEN 1
                        WHEN '对话' THEN 2
                        ELSE 3
                    END
            """
        else:
            order_clause = "ORDER BY id DESC"

        # 执行分页查询
        query = f"""
            SELECT *, 批次ID as batch_id FROM {table_name} 
            WHERE {where_clause}
            {order_clause}
            LIMIT ? OFFSET ?
        """
        cursor.execute(query, params)

        columns = [column[0] for column in cursor.description]
        results = [dict(zip(columns, row)) for row in cursor.fetchall()]

        total_pages = (total + page_size - 1) // page_size

        return {
            "data": results,
            "total": total,
            "page": page,
            "page_size": page_size,
            "total_pages": total_pages
        }
    except sqlite3.Error as e:
        logger.error(f"获取文案失败: {str(e)}")
        return {"error": str(e), "data": [], "total": 0, "page": page, "page_size": page_size}
    except Exception as e:
        logger.error(f"获取文案发生意外错误: {str(e)}")
        return {"error": str(e), "data": [], "total": 0, "page": page, "page_size": page_size}
    finally:
        if conn:
            if table_name in ["合格文案", "不合格文案"]:
                release_db_connection("wip", conn)
            else:
                release_db_connection("final", conn)


def update_text_content(table_name: str, text_id: int, new_content: str) -> bool:
    """更新文案内容（不移动表）"""
    conn = None
    try:
        if table_name in ["合格文案", "不合格文案"]:
            conn = connect_wip_db()
        elif table_name in ["能用文案", "完美文案", "需要微调"]:
            conn = connect_final_db()
        else:
            logger.error(f"无效的表名: {table_name}")
            return False

        cursor = conn.cursor()
        cursor.execute(f"""
            UPDATE {table_name}
            SET 文案内容 = ?
            WHERE id = ?
        """, (new_content, text_id))

        if cursor.rowcount == 0:
            logger.error(f"文案 {text_id} 在表 {table_name} 中不存在")
            return False

        conn.commit()
        logger.info(f"文案 {text_id} 在表 {table_name} 中更新成功")
        return True
    except sqlite3.Error as e:
        logger.error(f"更新文案内容失败: {str(e)}")
        return False
    except Exception as e:
        logger.error(f"更新文案内容发生意外错误: {str(e)}")
        return False
    finally:
        if conn:
            if table_name in ["合格文案", "不合格文案"]:
                release_db_connection("wip", conn)
            else:
                release_db_connection("final", conn)


def move_text(source_table: str, text_id: int, target_table: str) -> bool:
    """
    移动文案到其他表（修复批次ID传递问题）
    """
    source_conn = None
    target_conn = None
    try:
        if source_table == target_table:
            logger.warning(f"源表和目标表相同: {source_table}")
            return True

        # 获取源数据库连接
        if source_table in ["合格文案", "不合格文案"]:
            source_conn = connect_wip_db()
        elif source_table in ["能用文案", "完美文案", "需要微调"]:
            source_conn = connect_final_db()
        else:
            logger.error(f"无效的源表名: {source_table}")
            return False

        # 查询源记录
        cursor = source_conn.cursor()
        cursor.execute(f"SELECT * FROM {source_table} WHERE id=?", (text_id,))
        record = cursor.fetchone()
        if not record:
            logger.error(f"文案 {text_id} 在表 {source_table} 中不存在")
            return False

        # 获取列名并构建记录字典
        columns = [col[0] for col in cursor.description]
        record_dict = dict(zip(columns, record))

        # 获取批次ID（兼容不同字段名）
        batch_id = record_dict.get('批次ID', '')
        group_name = record_dict.get('组名', '')

        # 获取目标数据库连接
        if target_table in ["合格文案", "不合格文案"]:
            target_conn = connect_wip_db()
        elif target_table in ["能用文案", "完美文案", "需要微调"]:
            target_conn = connect_final_db()
        else:
            logger.error(f"无效的目标表名: {target_table}")
            return False

        # 插入到目标表（根据目标表结构调整字段）
        target_cursor = target_conn.cursor()

        # 通用字段映射（根据实际表结构调整）
        common_fields = [
            "文案内容", "性别年龄要求", "性格要求", "情景要求",
            "文案类型", "批次ID", "组名"
        ]

        placeholders = ", ".join(["?"] * len(common_fields))
        values = [record_dict[field] for field in common_fields]

        target_cursor.execute(
            f"INSERT INTO {target_table} ({', '.join(common_fields)}) VALUES ({placeholders})",
            values
        )

        # 从源表删除
        cursor.execute(f"DELETE FROM {source_table} WHERE id=?", (text_id,))

        # 提交事务
        source_conn.commit()
        target_conn.commit()
        logger.info(f"文案 {text_id} 从 {source_table} 移动到 {target_table} 成功")
        return True

    except sqlite3.Error as e:
        logger.error(f"移动文案失败: {str(e)}")
        if source_conn:
            source_conn.rollback()
        if target_conn:
            target_conn.rollback()
        return False
    except Exception as e:
        logger.error(f"移动文案发生意外错误: {str(e)}")
        return False
    finally:
        # 释放连接（使用正确的变量名）
        if source_table in ["合格文案", "不合格文案"] and source_conn:
            release_db_connection("wip", source_conn)
        elif source_table in ["能用文案", "完美文案", "需要微调"] and source_conn:
            release_db_connection("final", source_conn)

        if target_table in ["合格文案", "不合格文案"] and target_conn:
            release_db_connection("wip", target_conn)
        elif target_table in ["能用文案", "完美文案", "需要微调"] and target_conn:
            release_db_connection("final", target_conn)


def get_text_by_id(table_name: str, text_id: int) -> Dict:
    """根据ID获取文案详情（包含创建时间）"""
    conn = None
    try:
        if table_name in ["合格文案", "不合格文案"]:
            conn = connect_wip_db()
        elif table_name in ["能用文案", "完美文案", "需要微调"]:
            conn = connect_final_db()
        else:
            logger.error(f"无效的表名: {table_name}")
            return None

        cursor = conn.cursor()
        cursor.execute(f"SELECT * FROM {table_name} WHERE id=?", (text_id,))
        row = cursor.fetchone()
        if not row:
            return None

        columns = [column[0] for column in cursor.description]
        result = dict(zip(columns, row))

        if '创建时间' in result:
            result['create_time'] = result['创建时间']
        elif '原始创建时间' in result:
            result['create_time'] = result['原始创建时间']
        elif '审核通过时间' in result:
            result['create_time'] = result['审核通过时间']
        else:
            result['create_time'] = None

        return result
    except sqlite3.Error as e:
        logger.error(f"获取文案失败: {str(e)}")
        return None
    finally:
        if conn:
            if table_name in ["合格文案", "不合格文案"]:
                release_db_connection("wip", conn)
            else:
                release_db_connection("final", conn)


def create_prompt_record(batch_id: str, scene: str, prompt_content: str, count: int, traverse_order: str) -> bool:
    """创建提示词备案记录"""
    conn = None
    try:
        conn = connect_final_db()
        cursor = conn.cursor()

        cursor.execute("""
                       INSERT INTO 提示词备案表 (批次ID, 情景描述, 提示词内容, 生成数量, 遍历顺序)
                       VALUES (?, ?, ?, ?, ?)
                       """, (batch_id, scene, prompt_content, count, traverse_order))

        conn.commit()
        logger.info(f"提示词记录已创建，批次ID: {batch_id}，遍历顺序: {traverse_order}")
        return True
    except sqlite3.Error as e:
        logger.error(f"创建提示词记录失败: {str(e)}")
        return False
    except Exception as e:
        logger.error(f"创建提示词记录发生意外错误: {str(e)}")
        return False
    finally:
        if conn:
            release_db_connection("final", conn)


# ==================== DeepSeek API调用 ====================
def call_deepseek_api(prompt: str, temperature: float, batch_id: str = "") -> List[Dict]:
    """调用DeepSeek API生成文案（改进解析逻辑），并保存发送给AI的内容"""
    global current_api_key
    try:
        if not current_api_key:
            logger.error("未设置API密钥，无法调用API")
            return []

        headers = {
            "Authorization": f"Bearer {current_api_key}",
            "Content-Type": "application/json"
        }

        payload = {
            "model": "deepseek-chat",
            "messages": [
                {"role": "user", "content": prompt}
            ],
            "temperature": temperature,
            "max_tokens": 8000
        }

        # 保存发送给AI的内容
        request_id = str(int(time.time() * 1000))  # 生成唯一请求ID
        save_ai_sent_content(batch_id, payload, request_id)

        logger.info(f"调用DeepSeek API: {API_URL}")
        logger.debug(f"请求内容: {json.dumps(payload, ensure_ascii=False)[:500]}...")

        response = requests.post(
            API_URL,
            headers=headers,
            json=payload,
            timeout=60
        )
        response.raise_for_status()

        # 保存AI返回的原始内容
        response_data = response.json()
        save_ai_response_content(batch_id, {
            "status_code": response.status_code,
            "headers": dict(response.headers),
            "content": response_data
        }, request_id)

        if "choices" not in response_data or not response_data["choices"]:
            logger.error("API返回无效响应: 缺少choices字段")
            return []

        content = response_data["choices"][0]["message"]["content"].strip()
        logger.info(f"DeepSeek API调用成功，返回内容: {content[:500]}...")

        # 更灵活的CSV解析逻辑
        lines = [line.strip() for line in content.split('\n') if line.strip()]
        results = []

        # 找到数据开始的索引（跳过标题行）
        data_start_index = 0
        for i, line in enumerate(lines):
            if ("性格" in line and "年龄性别" in line and "文案类型" in line and "具体文案" in line) or \
                    ("性格" in line and "年龄性别" in line and "文案类型" in line and "文案内容" in line):
                data_start_index = i + 1
                break
            if "文案csv格式输出如下" in line:
                data_start_index = i + 1
                break

        # 处理数据行
        for line in lines[data_start_index:]:
            try:
                # 尝试多种分隔符
                if '\t' in line:  # 制表符分隔
                    parts = line.split('\t')
                else:  # 逗号分隔
                    parts = line.split(',')

                # 清理每个部分
                parts = [part.strip().strip('"').strip("'") for part in parts if part.strip()]

                if len(parts) >= 4:
                    # 提取关键字段
                    character = parts[0]
                    age_gender = parts[1]
                    text_type = parts[2]  # 直接使用API返回的文案类型
                    content_text = ','.join(parts[3:])  # 合并剩余部分作为具体文案

                    # 程序审查：检查并移除黑名单词汇
                    cleaned_content = content_text
                    for blackword in AppConstants.CONTENT_BLACKLIST:
                        cleaned_content = cleaned_content.replace(blackword, '')

                    # 如果清理后内容为空，则跳过保存
                    if not cleaned_content.strip():
                        logger.warning(f"跳过空内容文案: {line}")
                        continue

                    # 添加审查状态
                    result_item = {
                        "性格": character,
                        "年龄性别": age_gender,
                        "文案类型": text_type,  # 直接使用API返回的类型
                        "具体文案": cleaned_content,  # 使用清理后的内容
                        "审查状态": "待审核",
                        "拒绝原因": ""
                    }

                    results.append(result_item)
                else:
                    logger.warning(f"忽略不符合格式的行: {line}（字段数：{len(parts)}）")
            except Exception as e:
                logger.warning(f"解析行失败: {line}, 错误: {str(e)}")
                continue

        # 如果没有解析到有效数据，尝试最后的手段：直接提取所有非空行
        if not results:
            for line in lines:
                if line and not any(
                        keyword in line for keyword in ["文案csv格式输出如下", "性格,年龄性别,文案类型,具体文案"]):
                    # 移除黑名单词汇
                    cleaned_content = line
                    for blackword in AppConstants.CONTENT_BLACKLIST:
                        cleaned_content = cleaned_content.replace(blackword, '')

                    # 如果清理后内容为空，则跳过
                    if not cleaned_content.strip():
                        continue

                    results.append({
                        "性格": "未知",
                        "年龄性别": "未知",
                        "文案类型": "未知",
                        "具体文案": cleaned_content,
                        "审查状态": "待审核",
                        "拒绝原因": ""
                    })

        return results
    except Exception as e:
        logger.error(f"调用DeepSeek API失败: {str(e)}")
        return []


# ==================== 新增批量生成功能 ====================
def process_group_generation(group_data: Dict, batch_id: str) -> Dict:
    """
    处理一组提示词的生成
    """
    try:
        group_name = group_data.get("group_name", "")
        prompt = group_data.get("prompt", "")  # 组的完整提示词
        tasks_meta = group_data.get("tasks_meta", [])

        if not prompt or not tasks_meta:
            return {
                "status": "error",
                "message": "缺少必要的组数据: prompt 或 tasks_meta"
            }

        # 使用组的完整提示词调用API
        temperature = tasks_meta[0].get('temperature', 0.7) if tasks_meta else 0.7
        # 添加batch_id参数
        generated_texts = call_deepseek_api(prompt, temperature, batch_id)

        if not generated_texts:
            return {
                "status": "error",
                "message": "API调用返回空结果"
            }

        # 准备数据库记录
        records = []
        blacklist_items = []  # 新增：黑名单记录列表

        # 修改点：确保每个生成的内容都能找到对应的任务元数据
        for text in generated_texts:
            # 从生成内容中提取关键信息
            character_trait = text.get('性格', '')
            age_gender = text.get('年龄性别', '')
            text_type = text.get('文案类型', '未知')

            # 查找匹配的任务元数据
            matched_task = None
            for task in tasks_meta:
                if (task.get('character_trait') == character_trait and
                        task.get('age_gender') == age_gender):
                    matched_task = task
                    break

            # 如果没有完全匹配的，使用第一个任务元数据作为备用
            if not matched_task and tasks_meta:
                matched_task = tasks_meta[0]
                logger.warning(f"未找到完全匹配的任务元数据，使用备用: {character_trait}, {age_gender}")

            if matched_task:
                scene = matched_task.get('scene', '')
                # 使用API返回的审查状态
                status = text.get('审查状态', '待审核')
                reject_reason = text.get('拒绝原因', '')

                records.append((
                    text.get('具体文案', ''),
                    age_gender,
                    character_trait,
                    scene,
                    text_type,  # 使用API返回的文案类型
                    status,  # 使用API返回的审查状态
                    batch_id,
                    group_name,
                    reject_reason  # 添加拒绝原因
                ))

                # 新增：记录黑名单项目
                if text.get('审查状态') == '程序审核不通过':
                    blacklist_items.append({
                        "character_trait": character_trait,
                        "age_gender": age_gender,
                        "content": text.get('具体文案', ''),
                        "reason": text.get('拒绝原因', '未知原因')
                    })

        # 批量保存到数据库
        if records:
            # 修改batch_save_to_wip_db函数以处理拒绝原因字段
            success, saved_count = batch_save_to_wip_db(records)
            if not success:
                return {
                    "status": "error",
                    "message": "保存到数据库失败"
                }

        return {
            "status": "success",
            "group_name": group_name,
            "content": generated_texts,
            "tasks_meta": tasks_meta,
            "blacklist_items": blacklist_items,  # 新增：添加黑名单信息
            "saved_count": saved_count  # 新增：返回保存的记录数
        }

    except Exception as e:
        logger.error(f"处理组生成失败: {str(e)}")
        return {
            "status": "error",
            "message": f"处理组生成失败: {str(e)}"
        }


# ==================== DeepSeek余额查询 ====================
def get_deepseek_balance() -> Dict:
    """查询DeepSeek API余额 - 使用官方API"""
    global current_api_key
    try:
        if not current_api_key:
            return {"status": "error", "message": "未设置API密钥"}

        headers = {
            "Authorization": f"Bearer {current_api_key}",
            "Content-Type": "application/json"
        }

        # 使用官方API端点
        response = requests.get(
            "https://api.deepseek.com/v1/user/balance",
            headers=headers,
            timeout=10
        )

        if response.status_code == 200:
            balance_data = response.json()
            # 确保返回正确的数据结构
            return {
                "status": "success",
                "data": balance_data
            }
        else:
            return {
                "status": "error",
                "message": f"API请求失败: {response.status_code} - {response.text}"
            }

    except Exception as e:
        return {
            "status": "error",
            "message": f"查询余额失败: {str(e)}"
        }


# ==================== API端点 ====================
# 在DeepSeek余额查询函数中，确保返回正确的数据结构

@app.route('/api/deepseek_balance', methods=['GET'])
def deepseek_balance():
    """DeepSeek API余额查询端点"""
    result = get_deepseek_balance()
    if result.get("status") == "success":
        # 确保返回的数据结构包含balance字段
        balance_data = result.get("data", {})
        # 根据DeepSeek API的实际响应结构调整
        balance = balance_data.get("balance", 0)  # 假设API返回中有balance字段
        return jsonify({
            "status": "success",
            "data": {
                "balance": balance
            }
        })
    else:
        return jsonify(result)


@app.route('/api/ping', methods=['GET'])
def ping():
    """连接测试API"""
    return jsonify({
        "status": "success",
        "message": "pong",
        "server_ip": local_ip,
        "server_time": time.strftime("%Y-%m-%d %H:%M:%S")
    })


@app.route('/api/batch_generate', methods=['POST'])
def batch_generate_content():
    """批量生成文案API（按组处理优化）"""
    try:
        data = request.get_json()
        group_data = data.get('group_data')
        batch_id = data.get('batch_id')

        if not group_data or not batch_id:
            return jsonify({"status": "error", "message": "缺少必要参数"}), 400

        # 处理组数据
        result = process_group_generation(group_data, batch_id)

        if result.get("status") == "success":
            return jsonify({
                "status": "success",
                "results": result,
                "batch_id": batch_id
            })
        else:
            return jsonify({
                "status": "error",
                "message": result.get("message", "生成失败")
            }), 500

    except Exception as e:
        logger.error(f"批量生成文案失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/review', methods=['POST'])
def review_content():
    """审核文案API（单条）"""
    try:
        data = request.json
        text_id = data.get('text_id')
        decision = data.get('decision')
        adjusted_content = data.get('adjusted_content', '')
        reject_reason = data.get('reject_reason', '')

        if not text_id or not decision:
            return jsonify({"status": "error", "message": "缺少必要参数"}), 400

        success = human_review(text_id, decision, adjusted_content, reject_reason)

        if success:
            log_operation("审核文案", {
                "text_id": text_id,
                "decision": decision,
                "adjusted_content": adjusted_content,
                "reject_reason": reject_reason
            })
            return jsonify({"status": "success"})
        else:
            return jsonify({"status": "error", "message": "审核操作失败"}), 500
    except Exception as e:
        logger.error(f"审核文案时发生错误: {str(e)}")
        return jsonify({"status": "error", "message": f"服务器内部错误: {str(e)}"}), 500


@app.route('/api/batch_review', methods=['POST'])
def batch_review_content():
    """批量审核文案API"""
    try:
        data = request.json
        operations = data.get('operations', [])

        if not operations:
            return jsonify({"status": "error", "message": "没有提供操作数据"}), 400

        results = []
        for op in operations:
            text_id = op.get('text_id')
            decision = op.get('decision')
            adjusted_content = op.get('adjusted_content', '')
            reject_reason = op.get('reject_reason', '')

            if not text_id or not decision:
                results.append({
                    "text_id": text_id,
                    "status": "error",
                    "message": "缺少必要参数"
                })
                continue

            success = human_review(text_id, decision, adjusted_content, reject_reason)

            if success:
                log_operation("审核文案", {
                    "text_id": text_id,
                    "decision": decision,
                    "adjusted_content": adjusted_content,
                    "reject_reason": reject_reason
                })
                results.append({
                    "text_id": text_id,
                    "status": "success"
                })
            else:
                results.append({
                    "text_id": text_id,
                    "status": "error",
                    "message": "审核操作失败"
                })

        success_count = sum(1 for r in results if r["status"] == "success")
        error_count = len(results) - success_count

        return jsonify({
            "status": "success" if success_count > 0 else "error",
            "results": results,
            "success_count": success_count,
            "error_count": error_count
        })
    except Exception as e:
        logger.error(f"批量审核文案时发生错误: {str(e)}")
        return jsonify({"status": "error", "message": f"服务器内部错误: {str(e)}"}), 500


@app.route('/api/texts_by_table', methods=['GET'])
def get_texts_by_table_api():
    """按表名获取文案API（支持筛选、组ID和分页）"""
    try:
        table_name = request.args.get('table_name')
        status = request.args.get('status')
        search = request.args.get('search')
        group_id = request.args.get('group_id')
        page = int(request.args.get('page', 1))
        page_size = int(request.args.get('page_size', 10))

        if page < 1:
            page = 1

        valid_tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
        if table_name not in valid_tables:
            return jsonify({
                "status": "error",
                "message": f"无效的表名，可选值: {', '.join(valid_tables)}"
            }), 400

        result = get_texts_by_table(
            table_name,
            page,
            page_size,
            search,
            status,
            group_id
        )

        if "error" in result:
            return jsonify({"status": "error", "message": result["error"]}), 500

        return jsonify({
            "status": "success",
            "data": result["data"],
            "total": result["total"],
            "page": result["page"],
            "page_size": result["page_size"],
            "total_pages": result["total_pages"]
        })
    except Exception as e:
        logger.error(f"按表获取文案失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/update', methods=['POST'])
def update_text():
    """更新文案内容API"""
    try:
        data = request.json
        table_name = data.get('table_name')
        text_id = data.get('text_id')
        new_content = data.get('new_content')

        if not all([table_name, text_id, new_content]):
            return jsonify({"status": "error", "message": "缺少必要参数"}), 400

        success = update_text_content(table_name, text_id, new_content)

        if success:
            log_operation("更新文案", {
                "table_name": table_name,
                "text_id": text_id,
                "new_content": new_content[:100] + "..."
            })
            return jsonify({"status": "success"})
        else:
            return jsonify({"status": "error", "message": "更新文案失败"}), 500
    except Exception as e:
        logger.error(f"更新文案时发生错误: {str(e)}")
        return jsonify({"status": "error", "message": f"服务器内部错误: {str(e)}"}), 500


@app.route('/api/move', methods=['POST'])
def move_text_api():
    """移动文案API"""
    try:
        data = request.json
        source_table = data.get('source_table')
        text_id = data.get('text_id')
        target_table = data.get('target_table')

        if not all([source_table, text_id, target_table]):
            return jsonify({"status": "error", "message": "缺少必要参数"}), 400

        valid_tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
        if source_table not in valid_tables or target_table not in valid_tables:
            return jsonify({
                "status": "error",
                "message": f"无效的表名，可选值: {', '.join(valid_tables)}"
            }), 400

        success = move_text(source_table, int(text_id), target_table)

        if success:
            log_operation("移动文案", {
                "source_table": source_table,
                "text_id": text_id,
                "target_table": target_table
            })
            return jsonify({"status": "success"})
        else:
            return jsonify({"status": "error", "message": "移动文案失败"}), 500
    except Exception as e:
        logger.error(f"移动文案时发生错误: {str(e)}")
        return jsonify({"status": "error", "message": f"服务器内部错误: {str(e)}"}), 500


@app.route('/api/set_api_key', methods=['POST'])
def set_api_key():
    """设置API密钥API"""
    try:
        data = request.json
        api_key = data.get('api_key')

        if not api_key:
            return jsonify({
                "status": "error",
                "message": "未提供API密钥"
            }), 400

        if not is_valid_api_key(api_key):
            return jsonify({
                "status": "error",
                "message": "无效的API密钥格式"
            }), 400

        if save_api_key(api_key):
            return jsonify({
                "status": "success",
                "message": "API密钥已更新"
            })
        else:
            return jsonify({
                "status": "error",
                "message": "保存API密钥失败"
            }), 500

    except Exception as e:
        logger.error(f"设置API密钥失败: {str(e)}")
        return jsonify({
            "status": "error",
            "message": f"服务器内部错误: {str(e)}"
        }), 500


@app.route('/api/api_key_status', methods=['GET'])
def api_key_status():
    """获取API密钥状态"""
    return jsonify({
        "status": "success",
        "is_set": bool(current_api_key),
        "is_valid": is_valid_api_key(current_api_key) if current_api_key else False
    })


@app.route('/api/create_prompt_record', methods=['POST'])
def create_prompt_record_api():
    """创建提示词备案记录API"""
    conn = None
    try:
        data = request.json
        batch_id = data.get('batch_id')
        scene = data.get('scene')
        prompt_content = data.get('prompt_content')
        count = data.get('count')
        traverse_order = data.get('traverse_order', '未知')

        if not all([batch_id, scene, prompt_content, count]):
            return jsonify({
                "status": "error",
                "message": "缺少必要参数: batch_id, scene, prompt_content 或 count"
            }), 400

        conn = connect_final_db()
        cursor = conn.cursor()
        cursor.execute("""
                       INSERT INTO 提示词备案表 (批次ID, 情景描述, 提示词内容, 生成数量, 遍历顺序)
                       VALUES (?, ?, ?, ?, ?)
                       """, (batch_id, scene, prompt_content, count, traverse_order))

        conn.commit()
        logger.info(f"提示词记录已创建，批次ID: {batch_id}，遍历顺序: {traverse_order}")
        return jsonify({"status": "success"})
    except Exception as e:
        logger.error(f"创建提示词记录失败: {str(e)}")
        return jsonify({"status": "error", "message": f"服务器内部错误: {str(e)}"}), 500
    finally:
        if conn:
            release_db_connection("final", conn)


@app.route('/api/batch_info/<batch_id>', methods=['GET'])
def get_batch_info(batch_id):
    """获取批次详细信息API"""
    conn = None
    try:
        conn = connect_final_db()
        cursor = conn.cursor()

        # 获取提示词备案信息
        cursor.execute("""
                       SELECT 情景描述, 提示词内容, 创建时间, 遍历顺序
                       FROM 提示词备案表
                       WHERE 批次ID = ?
                       """, (batch_id,))
        prompt_record = cursor.fetchone()

        if not prompt_record:
            return jsonify({
                "status": "error",
                "message": "未找到该批次的提示词记录"
            }), 404

        # 获取批次名称
        cursor.execute("""
                       SELECT 批次名称
                       FROM 批次名称表
                       WHERE 批次ID = ?
                       """, (batch_id,))
        batch_name_result = cursor.fetchone()
        batch_name = batch_name_result[0] if batch_name_result else "未命名"

        # 获取各表数量统计
        tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
        stats = {}

        for table in tables:
            if table in ["合格文案", "不合格文案"]:
                db_conn = connect_wip_db()
            else:
                db_conn = connect_final_db()

            try:
                table_cursor = db_conn.cursor()
                table_cursor.execute(f"""
                    SELECT COUNT(*) FROM {table} WHERE 批次ID = ?
                """, (batch_id,))
                count = table_cursor.fetchone()[0]
                stats[table] = count
            finally:
                if table in ["合格文案", "不合格文案"]:
                    release_db_connection("wip", db_conn)
                else:
                    release_db_connection("final", db_conn)

        return jsonify({
            "status": "success",
            "data": {
                "batch_id": batch_id,
                "batch_name": batch_name,
                "scenario": prompt_record[0],
                "prompt_content": prompt_record[1],
                "create_time": prompt_record[2],
                "traverse_order": prompt_record[3],
                "statistics": stats
            }
        })
    except Exception as e:
        logger.error(f"获取批次信息失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            release_db_connection("final", conn)


@app.route('/api/balance', methods=['GET'])
def get_balance():
    """获取余额信息API"""
    try:
        balance = balance_manager.get_balance()
        return jsonify({
            "status": "success",
            "data": balance
        })
    except Exception as e:
        logger.error(f"获取余额失败: {str(e)}")
        return jsonify({
            "status": "error",
            "message": f"获取余额失败: {str(e)}"
        }), 500


@app.route('/api/balance', methods=['POST'])
def set_balance():
    """设置初始余额API"""
    try:
        data = request.json
        initial_balance = data.get('initial_balance')
        if initial_balance is None:
            return jsonify({
                "status": "error",
                "message": "缺少initial_balance参数"
            }), 400

        balance_manager.set_balance(float(initial_balance))
        return jsonify({
            "status": "success",
            "message": f"余额已设置为 ${initial_balance:.2f}"
        })
    except Exception as e:
        logger.error(f"设置余额失败: {str(e)}")
        return jsonify({
            "status": "error",
            "message": f"设置余额失败: {str(e)}"
        }), 500


@app.route('/api/balance/reset', methods=['POST'])
def reset_balance():
    """重置余额使用记录API"""
    try:
        balance_manager.reset_balance()
        return jsonify({
            "status": "success",
            "message": "余额使用记录已重置"
        })
    except Exception as e:
        logger.error(f"重置余额失败: {str(e)}")
        return jsonify({
            "status": "error",
            "message": f"重置余额失败: {str(e)}"
        }), 500


@app.route('/api/batch_ids', methods=['GET'])
def get_batch_ids():
    """获取批次ID列表API（包含批次名称）"""
    conn = None
    final_conn = None
    try:
        table_name = request.args.get('table_name')

        valid_tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
        if table_name not in valid_tables:
            return jsonify({
                "status": "error",
                "message": f"无效的表名，可选值: {', '.join(valid_tables)}"
            }), 400

        if table_name in ["合格文案", "不合格文案"]:
            conn = connect_wip_db()
        else:
            conn = connect_final_db()

        cursor = conn.cursor()

        cursor.execute(f"SELECT DISTINCT 批次ID FROM {table_name} WHERE 批次ID IS NOT NULL AND 批次ID != ''")
        batch_ids = [row[0] for row in cursor.fetchall()]

        final_conn = connect_final_db()
        final_cursor = final_conn.cursor()
        final_cursor.execute("SELECT 批次ID, 批次名称 FROM 批次名称表 WHERE 批次ID IN ({})".format(
            ','.join(['?'] * len(batch_ids))
        ), batch_ids)

        batch_names = {row[0]: row[1] for row in final_cursor.fetchall()}

        batch_info = []
        for batch_id in batch_ids:
            display_name = f"{batch_names.get(batch_id, '')} ({batch_id})" if batch_names.get(batch_id) else batch_id
            batch_info.append({
                "id": batch_id,
                "name": batch_names.get(batch_id, ""),
                "display_name": display_name
            })

        return jsonify({
            "status": "success",
            "batch_ids": batch_info
        })

    except Exception as e:
        logger.error(f"获取批次ID失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            if table_name in ["合格文案", "不合格文案"]:
                release_db_connection("wip", conn)
            else:
                release_db_connection("final", conn)
        if final_conn:
            release_db_connection("final", final_conn)


@app.route('/api/batch_names', methods=['POST'])
def set_batch_name():
    """设置批次名称API"""
    conn = None
    try:
        data = request.json
        batch_id = data.get('batch_id')
        batch_name = data.get('batch_name')

        if not batch_id or not batch_name:
            return jsonify({"status": "error", "message": "缺少必要参数"}), 400

        conn = connect_final_db()
        cursor = conn.cursor()

        cursor.execute("""
            INSERT OR REPLACE INTO 批次名称表 (批次ID, 批次名称)
            VALUES (?, ?)
        """, (batch_id, batch_name))

        conn.commit()
        return jsonify({"status": "success", "message": "批次名称已保存"})
    except Exception as e:
        logger.error(f"设置批次名称失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            release_db_connection("final", conn)


@app.route('/api/batch_names', methods=['GET'])
def get_batch_names():
    """获取批次名称列表API"""
    conn = None
    try:
        conn = connect_final_db()
        cursor = conn.cursor()

        cursor.execute("SELECT 批次ID, 批次名称 FROM 批次名称表 ORDER BY 创建时间 DESC")
        batch_names = {row[0]: row[1] for row in cursor.fetchall()}

        return jsonify({"status": "success", "data": batch_names})
    except Exception as e:
        logger.error(f"获取批次名称失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            release_db_connection("final", conn)


@app.route('/api/save_frontend_content', methods=['POST'])
def save_frontend_content_api():
    """保存前端原版内容API"""
    try:
        data = request.json
        batch_id = data.get('batch_id')

        if not batch_id:
            return jsonify({"status": "error", "message": "缺少批次ID"}), 400

        success = save_frontend_content(batch_id, data)

        if success:
            return jsonify({"status": "success", "message": "前端原版内容已保存"})
        else:
            return jsonify({"status": "error", "message": "保存前端原版内容失败"}), 500

    except Exception as e:
        logger.error(f"保存前端原版内容API失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/save_generated_content', methods=['POST'])
def save_generated_content_api():
    """保存生成原版内容API"""
    try:
        data = request.json
        batch_id = data.get('batch_id')
        content = data.get('content', [])

        if not batch_id:
            return jsonify({"status": "error", "message": "缺少批次ID"}), 400

        success = save_generated_content(batch_id, content)

        if success:
            return jsonify({"status": "success", "message": "生成原版内容已保存"})
        else:
            return jsonify({"status": "error", "message": "保存生成原版内容失败"}), 500

    except Exception as e:
        logger.error(f"保存生成原版内容API失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/batch_statistics/<batch_id>', methods=['GET'])
def get_batch_statistics(batch_id):
    """获取批次在所有表中的统计信息API"""
    try:
        tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
        statistics = {}

        for table in tables:
            if table in ["合格文案", "不合格文案"]:
                conn = connect_wip_db()
            else:
                conn = connect_final_db()

            try:
                cursor = conn.cursor()

                # 查询总数量
                cursor.execute(f"SELECT COUNT(*) FROM {table} WHERE 批次ID=?", (batch_id,))
                total = cursor.fetchone()[0]

                # 查询旁白数量 - 使用更灵活的条件
                cursor.execute(
                    f"SELECT COUNT(*) FROM {table} WHERE 批次ID=? AND (文案类型='旁白' OR 文案类型 LIKE '%旁白%')",
                    (batch_id,))
                narration = cursor.fetchone()[0]

                # 查询对话数量 - 使用更灵活的条件
                cursor.execute(
                    f"SELECT COUNT(*) FROM {table} WHERE 批次ID=? AND (文案类型='对话' OR 文案类型 LIKE '%对话%')",
                    (batch_id,))
                dialogue = cursor.fetchone()[0]

                statistics[table] = {
                    "total": total,
                    "narration": narration,
                    "dialogue": dialogue
                }
            finally:
                if table in ["合格文案", "不合格文案"]:
                    release_db_connection("wip", conn)
                else:
                    release_db_connection("final", conn)

        return jsonify({
            "status": "success",
            "data": statistics
        })
    except Exception as e:
        logger.error(f"获取批次统计信息失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/download_database', methods=['GET'])
def download_database():
    """下载数据库文件API"""
    try:
        db_type = request.args.get('type', 'wip')  # wip或final
        batch_id = request.args.get('batch_id', '')

        if db_type == 'wip':
            db_path = WIP_DB_PATH
            filename = f"运行中数据库_{batch_id if batch_id else '全部'}.db"
        elif db_type == 'final':
            db_path = FINAL_DB_PATH
            filename = f"最终成品数据库_{batch_id if batch_id else '全部'}.db"
        else:
            return jsonify({"status": "error", "message": "无效的数据库类型"}), 400

        # 检查文件是否存在
        if not os.path.exists(db_path):
            return jsonify({"status": "error", "message": "数据库文件不存在"}), 404

        # 如果指定了批次ID，创建该批次的临时数据库文件
        if batch_id:
            try:
                # 创建临时数据库文件
                temp_db_path = os.path.join(DB_DIR, f"temp_{filename}")

                # 连接到原数据库并创建临时数据库
                if db_type == 'wip':
                    source_conn = connect_wip_db()
                else:
                    source_conn = connect_final_db()

                # 创建临时数据库连接
                temp_conn = sqlite3.connect(temp_db_path)

                # 复制表结构
                source_conn.backup(temp_conn)

                # 关闭连接
                source_conn.close()
                temp_conn.close()

                # 使用临时数据库文件作为下载文件
                download_path = temp_db_path
            except Exception as e:
                logger.error(f"创建临时数据库失败: {str(e)}")
                # 如果创建临时数据库失败，返回完整数据库
                download_path = db_path
        else:
            download_path = db_path

        # 返回文件
        return send_file(
            download_path,
            as_attachment=True,
            download_name=filename,
            mimetype='application/x-sqlite3'
        )

    except Exception as e:
        logger.error(f"下载数据库失败: {str(e)}")
        return jsonify({"status": "error", "message": str(e)}), 500


# ==================== 主程序 ====================
if __name__ == '__main__':
    # 初始化数据库连接池
    init_db_pool()

    # 初始化数据库表结构
    initialize_databases()

    # 初始化内容保存目录
    initialize_content_directories()

    # 加载API密钥
    if load_api_key():
        logger.info(f"已加载API密钥: {current_api_key[:6]}...{current_api_key[-4:]}")
    else:
        logger.warning("未找到有效的API密钥，请通过前端设置")

    # 打印网络信息
    logger.info(f"服务器IP地址: {local_ip}")
    logger.info(f"服务器主机名: {socket.gethostname()}")
    logger.info("可用网络接口:")
    interfaces = ni.interfaces()
    for iface in interfaces:
        addrs = ni.ifaddresses(iface)
        if ni.AF_INET in addrs:
            for addr in addrs[ni.AF_INET]:
                logger.info(f"  {iface}: {addr['addr']}")

    # 打印API配置信息
    logger.info(f"DeepSeek API URL: {API_URL}")

    # 配置WSGI请求处理器
    WSGIRequestHandler.protocol_version = "HTTP/1.1"

    # 启动Flask应用
    app.run(
        host='0.0.0.0',
        port=5000,
        debug=False,
        threaded=True,
        use_reloader=False
    )