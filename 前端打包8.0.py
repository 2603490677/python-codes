import concurrent.futures
import json
import logging
import os
import socket
import subprocess
import sys
import time
import traceback
from functools import partial
from typing import Optional, Dict, List, Tuple
from urllib import request

import openpyxl
import requests
from PyQt5.QtCore import Qt, pyqtSignal, QThread, QTimer
from PyQt5.QtWidgets import (QApplication, QMainWindow, QTabWidget, QWidget, QVBoxLayout,
                             QHBoxLayout, QGroupBox, QFormLayout, QComboBox, QLabel,
                             QSlider, QTextEdit, QPushButton, QSplitter, QProgressBar,
                             QMessageBox, QListWidget, QListWidgetItem, QDialog,
                             QDialogButtonBox, QLineEdit, QLayout, QCheckBox, QScrollArea, QFrame, QFileDialog,
                             QGridLayout)
from openpyxl import Workbook

# 初始化日志记录器
logger = logging.getLogger(__name__)


# ====================
# 常量类 - 集中管理全局常量
# ====================
class AppConstants:
    """应用程序常量定义"""
    DEFAULT_PORT = 5000
    DEFAULT_PAGE_SIZE = 10
    DEFAULT_CONCURRENCY = 5
    DEFAULT_TEMPERATURE = 0.7

    # 角色性别年龄
    AGE_GENDER_TYPES = [
        "老年男性", "中年男性", "青年男性", "幼年男性",
        "幼年女性", "青年女性", "中年女性", "老年女性"
    ]

    # 角色性格特性
    CHARACTER_TRAITS = [
        "热心", "活泼", "张扬", "宽厚", "稳重",
        "直率", "温婉", "内敛", "孤僻", "狂傲",
        "尖酸", "穷凶", "刻薄", "冷血", "残酷",
        "幽蛰", "阴鸷", "恶毒"
    ]

    # 正面性格特性
    POSITIVE_TRAITS = [
        "热心", "活泼", "张扬", "宽厚", "稳重",
        "直率", "温婉", "内敛", "孤僻"
    ]

    # 负面性格特性
    NEGATIVE_TRAITS = [
        "狂傲", "尖酸", "穷凶", "刻薄", "冷血",
        "残酷", "幽蛰", "阴鸷", "恶毒"
    ]

    # 表名常量
    PROMPT_RECORDS_TABLE = "提示词备案表"
    ERROR_TEXTS_TABLE = "不合格文案"

    # API端点 - 与后端保持一致
    API_PING = "/api/ping"
    API_GENERATE = "/api/generate_content"
    API_BATCH_GENERATE = "/api/batch_generate"
    API_TEXTS = "/api/texts"
    API_TEXTS_BY_TABLE = "/api/texts_by_table"
    API_REVIEW = "/api/review"
    API_BATCH_REVIEW = "/api/batch_review"
    API_UPDATE = "/api/update"
    API_MOVE = "/api/move"
    API_BALANCE = "/api/balance"
    API_BALANCE_RESET = "/api/balance/reset"
    API_CREATE_PROMPT_RECORD = "/api/create_prompt_record"
    API_SET_API_KEY = "/api/set_api_key"
    API_KEY_STATUS = "/api/api_key_status"
    API_BATCH_IDS = "/api/batch_ids"
    API_BATCH_NAMES = "/api/batch_names"
    API_BATCH_INFO = "/api/batch_info"
    API_SAVE_FRONTEND_CONTENT = "/api/save_frontend_content"
    API_SAVE_GENERATED_CONTENT = "/api/save_generated_content"

# ====================
# 网络工具类
# ====================
class NetworkUtils:
    """网络工具类，提供网络相关功能"""
    @staticmethod
    def get_local_ip() -> str:
        """获取本机IP地址"""
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            s.close()
            return ip
        except:
            return "127.0.0.1"

    @staticmethod
    def detect_server_url(port: int = AppConstants.DEFAULT_PORT) -> str:
        """尝试检测后端服务器URL"""
        local_url = f"http://localhost:{port}"
        if NetworkUtils.check_server_connection(local_url):
            return local_url

        local_ip = NetworkUtils.get_local_ip()
        ip_url = f"http://{local_ip}:{port}"
        if NetworkUtils.check_server_connection(ip_url):
            return ip_url

        common_ips = ["192.168.1.1", "192.168.0.1", "10.0.0.1"]
        for ip in common_ips:
            test_url = f"http://{ip}:{port}"
            if NetworkUtils.check_server_connection(test_url):
                return test_url

        return ""

    @staticmethod
    def check_server_connection(url: str, timeout: int = 1) -> bool:
        """检查指定URL的服务器连接"""
        try:
            response = requests.get(f"{url}{AppConstants.API_PING}", timeout=timeout)
            return response.status_code == 200
        except:
            return False


# ====================
# API客户端基类
# ====================
class BaseAPIClient:
    """API客户端基类，封装公共请求逻辑"""
    SERVER_URL = ""

    @classmethod
    def _check_server_connection(cls, timeout: int = 3) -> bool:
        """检查与后端服务器的网络连接"""
        if not cls.SERVER_URL:
            return False
        try:
            response = requests.get(f"{cls.SERVER_URL}{AppConstants.API_PING}", timeout=timeout)
            return response.status_code == 200
        except Exception as e:
            print(f"连接检查失败: {str(e)}")
            return False

    @classmethod
    def _make_request(cls, method: str, endpoint: str,
                      data: Optional[Dict] = None,
                      params: Optional[Dict] = None,
                      max_retries: int = 3,
                      timeout: int = 30) -> Dict:
        """执行API请求的通用方法"""
        if not cls._check_server_connection():
            return {
                "status": "error",
                "message": f"无法连接到服务器 {cls.SERVER_URL}，请检查网络或后端服务状态"
            }

        url = f"{cls.SERVER_URL}{endpoint}"
        retries = 0
        last_error = None

        while retries < max_retries:
            try:
                if method == "GET":
                    response = requests.get(url, params=params, timeout=timeout)
                else:
                    response = requests.post(url, json=data, timeout=timeout)

                if response.status_code == 200:
                    return response.json()

                if response.status_code == 500 and "database is locked" in response.text:
                    retries += 1
                    if retries < max_retries:
                        time.sleep(2 ** retries)
                        continue
                    else:
                        return {
                            "status": "error",
                            "message": "数据库繁忙，请稍后再试"
                        }

                return {
                    "status": "error",
                    "message": f"服务器返回错误: HTTP {response.status_code} - {response.text}"
                }
            except requests.exceptions.RequestException as e:
                last_error = e
                retries += 1
                if retries < max_retries:
                    time.sleep(2 ** retries)

        return {
            "status": "error",
            "message": f"请求失败，重试{max_retries}次后仍无法连接: {str(last_error)}"
        }

# ====================
# 生成API客户端
# ====================
class GenerateAPIClient(BaseAPIClient):
    """生成API客户端，处理文案生成相关请求"""

    @classmethod
    def batch_generate_content(cls, group_data: Dict, batch_id: str, max_retries: int = 3) -> Dict:
        """批量生成内容API - 使用组数据"""
        return cls._make_request(
            "POST", AppConstants.API_BATCH_GENERATE,
            data={
                "group_data": group_data,
                "batch_id": batch_id
            },
            max_retries=max_retries,
            timeout=120
        )

    @classmethod
    def create_prompt_record(cls, batch_id: str, scene: str,
                             prompt_content: str, count: int,
                             traverse_order: str, max_retries: int = 2) -> Dict:
        """创建提示词备案记录"""
        return cls._make_request(
            "POST", AppConstants.API_CREATE_PROMPT_RECORD,
            data={
                "batch_id": batch_id,
                "scene": scene,
                "prompt_content": prompt_content,
                "count": count,
                "traverse_order": traverse_order
            },
            max_retries=max_retries
        )

# ====================
# 审核API客户端
# ====================
class ReviewAPIClient(BaseAPIClient):
    """审核API客户端，处理文案审核相关请求"""
    @classmethod
    def batch_review_texts(cls, operations: List[Dict], max_retries: int = 2) -> Dict:
        """批量审核文案API"""
        return cls._make_request(
            "POST", AppConstants.API_BATCH_REVIEW,
            data={"operations": operations},
            max_retries=max_retries
        )

    @classmethod
    def review_text(cls, text_id: int, decision: str,
                    adjusted_content: str = "", reject_reason: str = "",
                    max_retries: int = 2) -> Dict:
        """审核文案API"""
        return cls._make_request(
            "POST", AppConstants.API_REVIEW,
            data={
                "text_id": text_id,
                "decision": decision,
                "adjusted_content": adjusted_content,
                "reject_reason": reject_reason
            },
            max_retries=max_retries
        )


# ====================
# 管理API客户端
# ====================
class ManageAPIClient(BaseAPIClient):
    """管理API客户端，处理文案管理相关请求"""

    @classmethod
    def get_texts_by_table(cls, table_name: str, page: int = 1,
                           page_size: int = AppConstants.DEFAULT_PAGE_SIZE,
                           search: Optional[str] = None, group_id: Optional[str] = None,
                           max_retries: int = 2) -> Dict:
        """按表获取文案列表"""
        params = {
            "table_name": table_name,
            "page": page,
            "page_size": page_size
        }
        if search:
            params["search"] = search
        if group_id:
            params["group_id"] = group_id

        return cls._make_request(
            "GET", AppConstants.API_TEXTS_BY_TABLE,
            params=params,
            max_retries=max_retries
        )

    @classmethod
    def update_text(cls, table_name: str, text_id: int,
                    new_content: str, max_retries: int = 2) -> Dict:
        """更新文案API"""
        return cls._make_request(
            "POST", AppConstants.API_UPDATE,
            data={
                "table_name": table_name,
                "text_id": text_id,
                "new_content": new_content
            },
            max_retries=max_retries
        )

    @classmethod
    def move_text(cls, source_table: str, text_id: int,
                  target_table: str, max_retries: int = 5) -> Dict:
        """移动文案API"""
        return cls._make_request(
            "POST", AppConstants.API_MOVE,
            data={
                "source_table": source_table,
                "text_id": text_id,
                "target_table": target_table
            },
            max_retries=max_retries,
            timeout=30
        )

    @classmethod
    def get_batch_ids(cls, table_name: str, max_retries: int = 2) -> Dict:
        """获取批次ID列表"""
        try:
            result = cls._make_request(
                "GET", AppConstants.API_BATCH_IDS,
                params={"table_name": table_name},
                max_retries=max_retries
            )

            if result.get("status") == "success":
                batch_ids = result.get("batch_ids", [])
                if isinstance(batch_ids, list):
                    return {"status": "success", "batch_ids": batch_ids}
                else:
                    return {"status": "error", "message": "批次ID格式错误"}
            return result
        except Exception as e:
            print(f"Error getting batch IDs: {str(e)}")
            return {"status": "error", "message": str(e)}

    @classmethod
    def set_batch_name(cls, batch_id: str, batch_name: str, max_retries: int = 2) -> Dict:
        """设置批次名称"""
        return cls._make_request(
            "POST", AppConstants.API_BATCH_NAMES,
            data={
                "batch_id": batch_id,
                "batch_name": batch_name
            },
            max_retries=max_retries
        )

    @classmethod
    def get_batch_names(cls, max_retries: int = 2) -> Dict:
        """获取批次名称映射"""
        return cls._make_request(
            "GET", AppConstants.API_BATCH_NAMES,
            max_retries=max_retries
        )


# ====================
# 配置API客户端 - 添加get_balance方法
# ====================
class ConfigAPIClient(BaseAPIClient):
    """配置API客户端，处理系统配置相关请求"""

    @classmethod
    def get_balance(cls, max_retries: int = 2) -> Dict:
        """获取DeepSeek API余额"""
        return cls._make_request(
            "GET", "/api/deepseek_balance",
            max_retries=max_retries
        )

    # 保持其他方法不变
    @classmethod
    def set_api_key(cls, api_key: str, max_retries: int = 2) -> Dict:
        """设置API密钥"""
        return cls._make_request(
            "POST", AppConstants.API_SET_API_KEY,
            data={"api_key": api_key},
            max_retries=max_retries
        )

    @classmethod
    def get_api_key_status(cls, max_retries: int = 2) -> Dict:
        """获取API密钥状态"""
        return cls._make_request(
            "GET", AppConstants.API_KEY_STATUS,
            max_retries=max_retries
        )

# ====================
# 对话框基类
# ====================
class BaseDialog(QDialog):
    """对话框基类，提供通用对话框功能"""

    def __init__(self, title: str, size: Tuple[int, int], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setFixedSize(*size)  # 设置固定大小
        self.init_ui()  # 初始化UI

    def init_ui(self):
        """初始化UI，由子类实现"""
        raise NotImplementedError("子类必须实现init_ui方法")


# ====================
# 服务器配置对话框
# ====================
class ServerConfigDialog(BaseDialog):
    """服务器配置对话框，用于设置和测试后端服务器连接"""

    CONFIG_FILE = "server_config.json"  # 配置文件路径

    def __init__(self, parent: Optional[QWidget] = None):
        # 初始化属性
        self.last_ip = ""
        self.last_port = str(AppConstants.DEFAULT_PORT)

        # 调用父类初始化
        super().__init__("服务器配置", (400, 250), parent)

        # 加载配置
        self.load_config()  # 加载上次保存的配置

    def load_config(self):
        """从配置文件加载上次的服务器配置"""
        try:
            if os.path.exists(self.CONFIG_FILE):
                with open(self.CONFIG_FILE, "r", encoding="utf-8") as f:
                    config = json.load(f)
                    self.last_ip = config.get("ip", "")
                    self.last_port = config.get("port", str(AppConstants.DEFAULT_PORT))
            else:
                # 默认配置
                self.last_ip = ""
                self.last_port = str(AppConstants.DEFAULT_PORT)
        except:
            # 异常处理
            self.last_ip = ""
            self.last_port = str(AppConstants.DEFAULT_PORT)

    def save_config(self, ip: str, port: str):
        """保存当前服务器配置到文件"""
        try:
            config = {
                "ip": ip,
                "port": port
            }
            with open(self.CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
            # 更新内存中的配置
            self.last_ip = ip
            self.last_port = port
            # 更新全局服务器URL
            BaseAPIClient.SERVER_URL = f"http://{ip}:{port}"
        except Exception as e:
            print(f"保存服务器配置失败: {str(e)}")

    def init_ui(self):
        """初始化UI布局"""
        layout = QVBoxLayout()

        # 服务器地址输入表单
        form_layout = QFormLayout()

        # IP地址输入框
        self.ip_input = QLineEdit()
        self.ip_input.setPlaceholderText("例如: 192.168.1.100")
        self.ip_input.setText(self.last_ip)  # 设置上次保存的IP
        form_layout.addRow("服务器IP:", self.ip_input)

        # 端口输入框
        self.port_input = QLineEdit()
        self.port_input.setText(self.last_port)  # 设置上次保存的端口
        form_layout.addRow("端口号:", self.port_input)

        layout.addLayout(form_layout)

        # 检测按钮 - 自动检测服务器
        self.detect_btn = QPushButton("自动检测服务器")
        self.detect_btn.setStyleSheet("background-color: #1E90FF; color: white;")
        layout.addWidget(self.detect_btn)

        # 测试连接按钮
        self.test_btn = QPushButton("测试连接")
        self.test_btn.setStyleSheet("background-color: #32CD32; color: white;")
        self.test_btn.setEnabled(bool(self.ip_input.text()) and bool(self.port_input.text()))
        layout.addWidget(self.test_btn)

        # 状态标签
        self.status_label = QLabel("未测试")
        self.status_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.status_label)

        # 按钮组 (确定/取消)
        button_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        button_box.accepted.connect(self.on_accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.setLayout(layout)

        # 连接信号
        self.detect_btn.clicked.connect(self.detect_server)
        self.test_btn.clicked.connect(self.test_connection)
        self.ip_input.textChanged.connect(self.update_test_button)
        self.port_input.textChanged.connect(self.update_test_button)
        # 实时保存配置
        self.ip_input.textChanged.connect(lambda: self.save_config(self.ip_input.text(), self.port_input.text()))
        self.port_input.textChanged.connect(lambda: self.save_config(self.ip_input.text(), self.port_input.text()))

    def on_accept(self):
        """当用户点击确定时保存配置"""
        self.accept()

    def update_test_button(self):
        """当IP或端口变化时更新测试按钮状态"""
        ip = self.ip_input.text().strip()
        port = self.port_input.text().strip()
        self.test_btn.setEnabled(bool(ip) and bool(port))

    def detect_server(self):
        """尝试自动检测服务器"""
        detected_url = NetworkUtils.detect_server_url()
        if detected_url:
            # 解析IP和端口
            parts = detected_url.split("//")[-1].split(":")
            ip = parts[0]
            port = parts[1] if len(parts) > 1 else str(AppConstants.DEFAULT_PORT)

            self.ip_input.setText(ip)
            self.port_input.setText(port)
            self.status_label.setText(f"已检测到服务器: {detected_url}")
            self.status_label.setStyleSheet("color: green;")
            # 保存检测到的配置
            self.save_config(ip, port)
        else:
            self.status_label.setText("未能自动检测到服务器")
            self.status_label.setStyleSheet("color: red;")

    def test_connection(self):
        """测试服务器连接"""
        url = self.get_server_url()
        if not url:
            self.status_label.setText("无效的服务器地址")
            self.status_label.setStyleSheet("color: red;")
            return

        if NetworkUtils.check_server_connection(url):
            self.status_label.setText("连接成功!")
            self.status_label.setStyleSheet("color: green;")
            # 保存成功的配置
            self.save_config(self.ip_input.text().strip(), self.port_input.text().strip())
        else:
            self.status_label.setText("连接失败，请检查配置")
            self.status_label.setStyleSheet("color: red;")

    def get_server_url(self) -> str:
        """获取配置的服务器URL"""
        ip = self.ip_input.text().strip()
        port = self.port_input.text().strip()

        if not ip or not port:
            return ""

        # 确保端口是数字
        try:
            int(port)
        except ValueError:
            QMessageBox.warning(self, "配置错误", "端口号必须是数字")
            return ""

        return f"http://{ip}:{port}"


# ====================
# API密钥配置对话框
# ====================
class APIConfigDialog(BaseDialog):
    """API密钥配置对话框，用于设置和检查API密钥状态"""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__("API密钥配置", (400, 200), parent)
        self.api_key_status = {"is_set": False, "is_valid": False}  # 密钥状态

    def init_ui(self):
        """初始化UI布局"""
        layout = QVBoxLayout()

        form_layout = QFormLayout()

        # API密钥输入框
        self.api_key_input = QLineEdit()
        self.api_key_input.setPlaceholderText("输入DeepSeek API密钥")
        self.api_key_input.setEchoMode(QLineEdit.Password)  # 密码模式
        form_layout.addRow("API密钥:", self.api_key_input)

        # 密钥状态显示
        self.status_label = QLabel("状态: 未设置")
        self.status_label.setAlignment(Qt.AlignCenter)
        form_layout.addRow(self.status_label)

        layout.addLayout(form_layout)

        # 检查状态按钮
        self.check_status_btn = UIUtils.create_button("检查密钥状态", "#1E90FF", self.check_api_key_status)
        layout.addWidget(self.check_status_btn)

        # 按钮组 (确定/取消)
        button_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.setLayout(layout)

        # 初始检查密钥状态
        self.check_api_key_status()

    def check_api_key_status(self):
        """检查API密钥状态"""
        result = ConfigAPIClient.get_api_key_status()
        if result.get("status") == "success":
            self.api_key_status = {
                "is_set": result.get("is_set", False),
                "is_valid": result.get("is_valid", False)
            }
            if self.api_key_status["is_set"]:
                status_text = "已设置"
                if self.api_key_status["is_valid"]:
                    status_text += " (有效)"
                    self.status_label.setStyleSheet("color: green;")
                else:
                    status_text += " (无效)"
                    self.status_label.setStyleSheet("color: red;")
            else:
                status_text = "未设置"
                self.status_label.setStyleSheet("color: gray;")

            self.status_label.setText(f"状态: {status_text}")
        else:
            self.status_label.setText("获取状态失败")
            self.status_label.setStyleSheet("color: red;")

    def get_api_key(self) -> str:
        """获取输入的API密钥"""
        return self.api_key_input.text().strip()


# ====================
# 批次名称输入对话框
# ====================
class BatchNameDialog(QDialog):
    """批次名称输入对话框"""

    def __init__(self, batch_id: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.batch_id = batch_id
        self.batch_name = ""
        self.setWindowTitle("设置批次名称")
        self.setFixedSize(400, 200)
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout()

        # 批次ID显示
        id_label = QLabel(f"批次ID: {self.batch_id}")
        layout.addWidget(id_label)

        # 批次名称输入
        layout.addWidget(QLabel("批次名称:"))
        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("请输入批次名称...")
        layout.addWidget(self.name_input)

        # 按钮
        button_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.setLayout(layout)

    def get_batch_name(self) -> str:
        """获取输入的批次名称"""
        return self.name_input.text().strip()


# ====================
# 生成线程
# ====================
class GenerateThread(QThread):
    """生成线程，用于并发生成文案"""
    progress_updated = pyqtSignal(int, int, int)
    result_ready = pyqtSignal(dict)
    prompt_record_created = pyqtSignal(str, int)

    def __init__(self, task_groups: List[Dict], concurrency: int = AppConstants.DEFAULT_CONCURRENCY,
                 expected_count: int = 0):
        super().__init__()
        self.task_groups = task_groups
        self.concurrency = concurrency
        self.expected_count = expected_count  # 预期生成数量
        self.all_results = []
        self.batch_counter = self.load_batch_counter()
        self.batch_id = self.get_batch_id()
        self.prompt_preview_content = ""
        self.batch_name = ""
        self.traverse_order = ""
        self.actual_count = 0  # 实际生成数量

        if not self.batch_counter:
            self.batch_counter = {}

    def set_batch_name(self, name: str):
        """设置批次名称"""
        self.batch_name = name

    def get_batch_id(self) -> str:
        """获取当天的批次ID（格式: YYYYMMDD-NNN）"""
        today = time.strftime("%Y%m%d")
        batch_number = self.get_batch_number()
        return f"{today}-{batch_number:03d}"

    def get_batch_number(self) -> int:
        """获取当天的批次序号"""
        today = time.strftime("%Y%m%d")
        if self.batch_counter.get(today) is None:
            self.batch_counter[today] = 0
        self.batch_counter[today] += 1
        self.save_batch_counter()
        return self.batch_counter[today]

    def load_batch_counter(self) -> Dict:
        """从文件加载批次计数器"""
        counter = {}
        try:
            if os.path.exists("batch_counter.json"):
                with open("batch_counter.json", "r", encoding="utf-8") as f:
                    counter = json.load(f)
        except:
            pass
        return counter

    def save_batch_counter(self):
        """保存批次计数器到文件"""
        try:
            with open("batch_counter.json", "w", encoding="utf-8") as f:
                json.dump(self.batch_counter, f, ensure_ascii=False, indent=2)
        except:
            pass

    def run(self):
        """线程主运行方法"""
        try:
            total_groups = len(self.task_groups)
            completed_groups = 0

            self.save_frontend_content()

            if self.task_groups and self.task_groups[0]['tasks']:
                scene = self.task_groups[0]['tasks'][0]['scene']
                prompt_content = self.prompt_preview_content
                self.create_prompt_record(scene, prompt_content, total_groups, self.traverse_order)

            if self.batch_name:
                self.save_batch_name()

            with concurrent.futures.ThreadPoolExecutor(max_workers=self.concurrency) as executor:
                future_to_group = {}

                for group_index, group in enumerate(self.task_groups):
                    future = executor.submit(self.process_group, group)
                    future_to_group[future] = group_index

                for future in concurrent.futures.as_completed(future_to_group):
                    group_index = future_to_group[future]
                    result = future.result()

                    self.handle_group_result(group_index, result)
                    completed_groups += 1
                    progress = int((completed_groups / total_groups) * 100)
                    # 发送组进度而不是任务进度
                    self.progress_updated.emit(progress, completed_groups, total_groups)

            self.save_generated_content(self.all_results)

            # 检查生成数量是否达到预期
            if self.expected_count > 0 and self.actual_count < self.expected_count:
                self.result_ready.emit({
                    "status": "warning",
                    "message": f"生成数量不足: 预期 {self.expected_count} 条，实际生成 {self.actual_count} 条",
                    "data": self.all_results,
                    "batch_id": self.batch_id,
                    "expected_count": self.expected_count,
                    "actual_count": self.actual_count
                })
            else:
                self.result_ready.emit({
                    "status": "success",
                    "data": self.all_results,
                    "batch_id": self.batch_id,
                    "expected_count": self.expected_count,
                    "actual_count": self.actual_count
                })

        except Exception as e:
            self.result_ready.emit({"status": "error", "message": str(e)})

    def process_group(self, group):
        """处理一整组提示词，调用后端批量API"""
        group_data = {
            "group_name": group["group_name"],
            "prompt": group["prompt"],  # 使用组的完整提示词
            "tasks_meta": group["tasks"]  # 组的任务元数据
        }

        result = GenerateAPIClient.batch_generate_content(
            group_data=group_data,
            batch_id=self.batch_id
        )
        return result

    def handle_group_result(self, group_index, result):
        """处理单组结果 - 优化错误处理和数据结构"""
        if result.get("status") == "success":
            # 确保结果数据结构正确
            results_data = result.get("results", {})
            group_result = {
                "group_name": results_data.get("group_name", f"组{group_index}"),
                "content": results_data.get("content", []),
                "meta": results_data.get("tasks_meta", []),
                "count": len(results_data.get("content", []))  # 记录本组生成数量
            }
            self.all_results.append(group_result)
            self.actual_count += group_result["count"]  # 累加实际生成数量
        else:
            error_message = result.get("message", "未知错误")
            logger.error(f"第{group_index}组生成失败: {error_message}")
            self.all_results.append({
                "status": "error",
                "message": error_message,
                "group_index": group_index
            })

    def save_batch_name(self):
        """保存批次名称到数据库"""
        try:
            result = ManageAPIClient.set_batch_name(self.batch_id, self.batch_name)
            if result.get("status") == "success":
                logger.info(f"批次名称已保存: {self.batch_name} ({self.batch_id})")
            else:
                logger.error(f"保存批次名称失败: {result.get('message', '未知错误')}")
        except Exception as e:
            logger.error(f"保存批次名称异常: {str(e)}")

    def create_prompt_record(self, scene: str, prompt_content: str, count: int, traverse_order: str):
        """创建提示词备案记录"""
        try:
            response = GenerateAPIClient.create_prompt_record(
                batch_id=self.batch_id,
                scene=scene,
                prompt_content=prompt_content,
                count=count,
                traverse_order=traverse_order
            )

            if response.get("status") == "success":
                self.prompt_record_created.emit(self.batch_id, count)
            else:
                print(f"创建提示词记录失败: {response.get('message', '未知错误')}")
        except Exception as e:
            print(f"创建提示词记录异常: {str(e)}")

    def save_frontend_content(self):
        """保存前端原版内容到后端"""
        try:
            frontend_content = {
                "batch_id": self.batch_id,
                "scene": self.task_groups[0]['tasks'][0]['scene'] if self.task_groups and self.task_groups[0][
                    'tasks'] else "",
                "character_traits": list(
                    set([task['character_trait'] for group in self.task_groups for task in group['tasks']])),
                "age_genders": list(set([task['age_gender'] for group in self.task_groups for task in group['tasks']])),
                "temperature": self.task_groups[0]['tasks'][0]['temperature'] if self.task_groups and
                                                                                 self.task_groups[0]['tasks'] else 0.7,
                "prompt_preview": self.prompt_preview_content,
                "traverse_order": self.traverse_order,
                "save_time": time.strftime("%Y-%m-%d %H:%M:%S")
            }

            response = requests.post(
                f"{BaseAPIClient.SERVER_URL}{AppConstants.API_SAVE_FRONTEND_CONTENT}",
                json=frontend_content,
                timeout=10
            )

            if response.status_code == 200:
                logger.info(f"前端原版内容已保存，批次ID: {self.batch_id}")
            else:
                logger.error(f"保存前端原版内容失败: {response.text}")

        except Exception as e:
            logger.error(f"保存前端原版内容异常: {str(e)}")

    def save_generated_content(self, results):
        """保存生成原版内容到后端"""
        try:
            generated_content = []
            for result in results:
                if isinstance(result, dict) and "content" in result:
                    generated_content.append(result["content"])

            if generated_content:
                response = requests.post(
                    f"{BaseAPIClient.SERVER_URL}{AppConstants.API_SAVE_GENERATED_CONTENT}",
                    json={
                        "batch_id": self.batch_id,
                        "content": generated_content
                    },
                    timeout=10
                )

                if response.status_code == 200:
                    logger.info(f"生成原版内容已保存，批次ID: {self.batch_id}")
                else:
                    logger.error(f"保存生成原版内容失败: {response.text}")
            else:
                logger.warning("没有生成内容可保存")

        except Exception as e:
            logger.error(f"保存生成原版内容异常: {str(e)}")

# ====================
# UI工具类
# ====================
class UIUtils:
    """UI工具类，提供UI组件创建辅助方法"""

    @staticmethod
    def create_labeled_input(label_text: str, input_widget: QWidget,
                             layout: QLayout, stretch: int = 0) -> None:
        """创建带标签的输入控件"""
        if isinstance(layout, QFormLayout):
            layout.addRow(label_text, input_widget)
        else:
            h_layout = QHBoxLayout()
            h_layout.addWidget(QLabel(label_text))
            h_layout.addWidget(input_widget, stretch)
            layout.addLayout(h_layout)

    @staticmethod
    def create_button(text: str, color: str, callback,
                      fixed_height: Optional[int] = None) -> QPushButton:
        """创建样式化按钮"""
        button = QPushButton(text)
        button.setStyleSheet(f"background-color: {color}; color: white; font-weight: bold;")
        if fixed_height:
            button.setFixedHeight(fixed_height)
        if callback:
            button.clicked.connect(callback)
        return button

    @staticmethod
    def create_group_box(title: str, layout: QLayout) -> QGroupBox:
        """创建分组框"""
        group = QGroupBox(title)
        group.setLayout(layout)
        return group


# ====================
# 生成标签页基类
# ====================
class BaseGenerateTab(QWidget):
    """生成标签页基类，提供公共生成功能"""
    refresh_needed = pyqtSignal()
    status_message = pyqtSignal(str, int)

    def __init__(self):
        super().__init__()
        self.current_temperature = AppConstants.DEFAULT_TEMPERATURE
        self.concurrency = AppConstants.DEFAULT_CONCURRENCY
        self.preset_descriptions = {}
        self.prompt_framework = ""
        self.init_prompt_framework()
        self.init_preset_descriptions()
        self.init_ui()

    def init_prompt_framework(self):
        """初始化提示词框架表 - 仅从Excel读取，不创建默认"""
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        excel_path = os.path.join(desktop_path, "提示词框架.xlsx")

        # 检查文件是否存在，不存在则提示用户创建
        if not os.path.exists(excel_path):
            QMessageBox.critical(
                self,
                "提示词框架文件缺失",
                f"未找到提示词框架文件:\n{excel_path}\n\n"
                "请先在桌面创建'提示词框架.xlsx'文件，并按照要求格式填写内容。"
            )
            self.prompt_framework = ""
            return

        # 文件存在则加载
        try:
            workbook = openpyxl.load_workbook(excel_path)
            sheet = workbook.active
            framework_lines = []
            for row in sheet.iter_rows(min_row=1, values_only=True):
                if row and row[0]:
                    framework_lines.append(str(row[0]))
            self.prompt_framework = "\n".join(framework_lines)
            print(f"成功加载提示词框架，长度: {len(self.prompt_framework)} 字符")
        except Exception as e:
            print(f"加载提示词框架失败: {str(e)}")
            QMessageBox.critical(
                self,
                "加载失败",
                f"加载提示词框架文件时出错:\n{excel_path}\n错误: {str(e)}\n"
                "请检查文件格式是否正确。"
            )
            self.prompt_framework = ""

    def init_preset_descriptions(self):
        """初始化预设提示词表，读取键值对"""
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        excel_path = os.path.join(desktop_path, "预设提示词.xlsx")

        # 检查文件是否存在，不存在则创建
        if not os.path.exists(excel_path):
            try:
                wb = Workbook()
                ws = wb.active
                # 修改表头，增加列
                ws.append(["能级-亲和键", "能级-亲和值", "", "年龄-性别键", "年龄-性别值"])
                wb.save(excel_path)
                print(f"创建新的预设提示词文件: {excel_path}")
            except Exception as e:
                print(f"创建预设提示词文件失败: {str(e)}")
                QMessageBox.warning(self, "文件创建失败",
                                    f"无法创建预设提示词文件:\n{excel_path}\n错误: {str(e)}")
                # 使用空字典
                self.preset_descriptions = {}
                return

        # 加载预设提示词
        try:
            workbook = openpyxl.load_workbook(excel_path)
            sheet = workbook.active
            self.preset_descriptions = {}

            # 遍历行加载数据
            for row_idx, row in enumerate(sheet.iter_rows(min_row=1, values_only=True), start=1):
                if row_idx == 1:  # 跳过表头
                    continue

                # 确保至少有5列数据
                if not row or len(row) < 5:
                    continue

                # 处理性格/特性键值对
                trait_key = str(row[0]).strip() if row[0] else ""
                trait_value = str(row[1]).strip() if len(row) > 1 and row[1] else ""

                # 处理性别/年龄键值对
                age_gender_key = str(row[3]).strip() if len(row) > 3 and row[3] else ""
                age_gender_value = str(row[4]).strip() if len(row) > 4 and row[4] else ""

                # 添加性格特性键值对
                if trait_key:
                    self.preset_descriptions[trait_key] = trait_value
                    # 同时添加"的"连接的组合键
                    if age_gender_key:
                        combined_key = f"{trait_key}的{age_gender_key}"
                        self.preset_descriptions[combined_key] = trait_value

                # 添加性别年龄键值对
                if age_gender_key:
                    self.preset_descriptions[age_gender_key] = age_gender_value
                    # 同时添加"的"连接的组合键
                    if trait_key:
                        combined_key = f"{trait_key}的{age_gender_key}"
                        self.preset_descriptions[combined_key] = age_gender_value

            print(f"成功加载 {len(self.preset_descriptions)} 条预设描述")
        except Exception as e:
            print(f"加载预设提示词失败: {str(e)}")
            QMessageBox.warning(self, "预设提示词加载失败",
                                f"加载预设提示词文件时出错:\n{excel_path}\n错误: {str(e)}\n"
                                "将使用空预设。")
            # 使用空字典
            self.preset_descriptions = {}

    def init_ui(self):
        """初始化UI布局"""
        main_layout = QVBoxLayout()
        main_layout.setSpacing(15)

        # 顶部控制面板
        control_layout = QHBoxLayout()
        control_layout.setSpacing(10)

        # 左侧：生成控制
        left_control = UIUtils.create_group_box("生成控制", self.create_left_control_layout())
        control_layout.addWidget(left_control, 3)

        # 中间：API使用数据
        api_control = UIUtils.create_group_box("API使用数据", self.create_api_control_layout())
        control_layout.addWidget(api_control, 2)

        # 右侧：情景输入
        right_control = UIUtils.create_group_box("情景输入", self.create_right_control_layout())
        control_layout.addWidget(right_control, 5)

        main_layout.addLayout(control_layout)

        # 底部预览区域
        preview_splitter = QSplitter(Qt.Horizontal)

        # 提示词预览
        prompt_group = UIUtils.create_group_box("提示词预览", self.create_prompt_layout())
        preview_splitter.addWidget(prompt_group)

        # 生成文本预览
        result_group = UIUtils.create_group_box("生成文本预览", self.create_result_layout())
        preview_splitter.addWidget(result_group)

        preview_splitter.setSizes([400, 400])
        main_layout.addWidget(preview_splitter, 1)

        # 进度条
        progress_layout = QHBoxLayout()
        progress_layout.addStretch()

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFixedHeight(20)
        self.progress_bar.setFixedWidth(300)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 1px solid #1E90FF;
                border-radius: 5px;
                text-align: center;
                background-color: #F0F8FF;
            }
            QProgressBar::chunk {
                background-color: #1E90FF;
                border-radius: 4px;
            }
        """)

        # 任务计数器
        self.task_counter = QLabel("任务: 0/0")
        progress_layout.addWidget(self.task_counter)
        progress_layout.addWidget(self.progress_bar)
        progress_layout.addStretch()
        main_layout.addLayout(progress_layout)

        self.setLayout(main_layout)

        # 连接信号
        self.temp_slider.valueChanged.connect(self.update_temp_label)
        self.concurrency_slider.valueChanged.connect(self.update_concurrency_label)
        self.generate_btn.clicked.connect(self.generate_prompt)
        self.preset_mode_combo.currentIndexChanged.connect(self.update_prompt_preview)
        self.preset_mode_combo.currentIndexChanged.connect(self.toggle_input_visibility)
        self.age_gender_combo.currentIndexChanged.connect(self.update_prompt_preview)
        self.trait_combo.currentIndexChanged.connect(self.update_prompt_preview)
        self.scene_input.textChanged.connect(self.update_prompt_preview)
        self.custom_input.textChanged.connect(self.update_prompt_preview)

        # 初始更新UI
        self.update_prompt_preview()
        self.update_api_balance()

    def create_left_control_layout(self) -> QLayout:
        """创建左侧控制面板布局"""
        layout = QFormLayout()
        layout.setSpacing(15)

        # 预设模式下拉框
        self.preset_mode_combo = QComboBox()
        self.preset_mode_combo.addItems(["性别/年龄预设", "性格/特性预设", "遍历生成预设", "自定义模式"])
        layout.addRow("预设模式:", self.preset_mode_combo)

        # 性别/年龄下拉框
        self.age_gender_combo = QComboBox()
        self.age_gender_combo.addItems(AppConstants.AGE_GENDER_TYPES)
        self.age_gender_combo.setVisible(False)  # 初始隐藏
        layout.addRow("选择性别/年龄:", self.age_gender_combo)

        # 性格特性下拉框
        self.trait_combo = QComboBox()
        self.trait_combo.addItems(AppConstants.CHARACTER_TRAITS)
        self.trait_combo.setVisible(False)  # 初始隐藏
        layout.addRow("选择性格/特性:", self.trait_combo)

        # 自定义输入框
        self.custom_input = QTextEdit()
        self.custom_input.setPlaceholderText(
            "每行输入一个人设描述，格式为：\n'性格的年龄性别'\n例如：\n'热心的老年男性'\n'活泼的幼年女性'")
        self.custom_input.setMaximumHeight(80)
        self.custom_input.setVisible(False)  # 初始隐藏
        layout.addRow("自定义输入:", self.custom_input)

        # 温度控制
        temp_layout = QHBoxLayout()
        self.temp_label = QLabel(str(self.current_temperature))
        self.temp_slider = QSlider(Qt.Horizontal)
        self.temp_slider.setRange(1, 20)
        self.temp_slider.setValue(int(self.current_temperature * 10))
        self.temp_slider.setTickPosition(QSlider.TicksBelow)
        self.temp_slider.setTickInterval(1)
        temp_layout.addWidget(QLabel("温度:"))
        temp_layout.addWidget(self.temp_slider)
        temp_layout.addWidget(self.temp_label)
        layout.addRow(temp_layout)

        # 并发数控制
        concurrency_layout = QHBoxLayout()
        self.concurrency_label = QLabel(str(self.concurrency))
        self.concurrency_slider = QSlider(Qt.Horizontal)
        self.concurrency_slider.setRange(1, 20)
        self.concurrency_slider.setValue(self.concurrency)
        self.concurrency_slider.setTickPosition(QSlider.TicksBelow)
        self.concurrency_slider.setTickInterval(1)
        concurrency_layout.addWidget(QLabel("并发数:"))
        concurrency_layout.addWidget(self.concurrency_slider)
        concurrency_layout.addWidget(self.concurrency_label)
        layout.addRow(concurrency_layout)

        return layout

    def create_api_control_layout(self) -> QLayout:
        """创建API控制面板布局"""
        layout = QVBoxLayout()
        self.api_preview = QTextEdit()
        self.api_preview.setReadOnly(True)
        self.api_preview.setMaximumHeight(150)
        layout.addWidget(self.api_preview)
        return layout

    def create_right_control_layout(self) -> QLayout:
        """创建右侧控制面板布局"""
        layout = QVBoxLayout()
        self.scene_input = QTextEdit()
        self.scene_input.setPlaceholderText("输入对话情景...")
        layout.addWidget(self.scene_input)

        # 生成按钮
        self.generate_btn = UIUtils.create_button(
            "生成文案", "#1E90FF", None, 40)
        layout.addWidget(self.generate_btn)

        return layout

    def create_prompt_layout(self) -> QLayout:
        """创建提示词预览布局"""
        layout = QVBoxLayout()
        self.prompt_preview = QTextEdit()
        self.prompt_preview.setReadOnly(True)
        layout.addWidget(self.prompt_preview)
        return layout

    def create_result_layout(self) -> QLayout:
        """创建结果预览布局"""
        layout = QVBoxLayout()
        self.result_preview = QTextEdit()
        self.result_preview.setReadOnly(True)
        layout.addWidget(self.result_preview)
        return layout

    def toggle_input_visibility(self):
        """根据选择的预设模式切换输入控件可见性"""
        mode = self.preset_mode_combo.currentIndex()
        self.age_gender_combo.setVisible(False)
        self.trait_combo.setVisible(False)
        self.custom_input.setVisible(False)

        if mode == 0:
            self.age_gender_combo.setVisible(True)
        elif mode == 1:
            # 模式1不需要选择性格特性，所以隐藏下拉框
            self.trait_combo.setVisible(False)
        elif mode == 3:
            self.custom_input.setVisible(True)

        self.update_prompt_preview()

    def update_temp_label(self):
        """更新温度标签显示"""
        value = self.temp_slider.value()
        self.current_temperature = value / 10.0
        self.temp_label.setText(f"{self.current_temperature:.1f}")
        self.update_prompt_preview()

    def update_concurrency_label(self):
        """更新并发数标签显示"""
        self.concurrency = self.concurrency_slider.value()
        self.concurrency_label.setText(str(self.concurrency))

    def update_prompt_preview(self) -> str:
        """更新提示词预览（子类必须实现）"""
        raise NotImplementedError("子类必须实现update_prompt_preview方法")

    def update_api_balance(self):
        """更新API余额显示 - 使用DeepSeek官方API"""
        result = ConfigAPIClient.get_balance()
        if result.get("status") == "success":
            balance_data = result.get("data", {})
            # 根据DeepSeek API的实际响应结构调整
            balance = balance_data.get("balance", 0)

            # 格式化余额显示
            balance_info = f"DeepSeek API余额: {balance}"
            self.api_preview.setText(balance_info)
        else:
            error_msg = result.get("message", "获取余额失败")
            self.api_preview.setText(f"错误: {error_msg}")

    def generate_prompt(self):
        """生成文案（子类必须实现）"""
        raise NotImplementedError("子类必须实现generate_prompt方法")

    def handle_generation_result(self, result: Dict):
        """处理生成结果（优化按组处理逻辑，适配后端数据结构）"""
        try:
            # 检查生成数量是否达到预期
            if result.get("status") == "warning":
                # 弹出警告对话框
                QMessageBox.warning(
                    self,
                    "生成数量不足",
                    f"生成数量不足: 预期 {result.get('expected_count', 0)} 条，实际生成 {result.get('actual_count', 0)} 条\n\n"
                    "可能的原因:\n"
                    "1. 部分文案包含黑名单词汇已被过滤\n"
                    "2. API返回格式不符合要求\n"
                    "3. 网络连接问题导致部分请求失败"
                )
            if result.get("status") == "success" or result.get("status") == "warning":
                all_results = []
                results_data = result.get("data", [])
                expected_count = result.get("expected_count", 0)
                actual_count = result.get("actual_count", 0)

                # 处理批量API返回的结果
                for group_result in results_data:
                    if isinstance(group_result, dict) and "content" in group_result:
                        # 按组处理结果
                        group_name = group_result.get("group_name", "未知组")
                        content_list = group_result.get("content", [])
                        meta_list = group_result.get("meta", [])

                        # 确保元数据和内容列表长度一致
                        min_length = min(len(content_list), len(meta_list))

                        for i in range(min_length):
                            content_item = content_list[i]
                            meta_item = meta_list[i]

                            # 处理API返回的数据结构
                            if isinstance(content_item, dict):
                                # 提取API返回的数据
                                api_data = content_item

                                # 获取性格和年龄性别 - 优先使用API返回的数据
                                trait = api_data.get("性格", meta_item.get("character_trait", "未知性格"))
                                age_gender = api_data.get("年龄性别", meta_item.get("age_gender", "未知年龄性别"))

                                # 提取具体文案内容
                                content = self.extract_full_content(content_item)

                                # 获取文案类型
                                text_type = api_data.get("文案类型", "未知")

                                task_coordinate = f"{trait}的{age_gender}"
                                result_text = f"组: {group_name}\nNPC人设: {task_coordinate}\n文案类型: {text_type}\n{content}\n"
                                all_results.append(result_text)
                            else:
                                # 处理非字典格式的内容
                                trait = meta_item.get("character_trait", "未知")
                                age_gender = meta_item.get("age_gender", "未知")
                                task_coordinate = f"{trait}的{age_gender}"
                                result_text = f"组: {group_name}\nNPC人设: {task_coordinate}\n内容: {str(content_item)}\n"
                                all_results.append(result_text)

                    elif isinstance(group_result, dict) and group_result.get("status") == "error":
                        # 处理整组错误
                        error_msg = group_result.get("message", "未知错误")
                        all_results.append(f"组错误: {error_msg}")

                # 显示结果
                if all_results:
                    result_text = "\n\n".join(all_results)

                    # 添加数量信息
                    if result.get("status") == "warning":
                        result_text = f"警告: {result.get('message', '生成数量不足')}\n\n{result_text}"

                    self.result_preview.setText(result_text)
                    self.task_counter.setText(f"组进度: {len(all_results)}/{len(all_results)}")
                else:
                    self.result_preview.setText("生成完成，但没有有效结果")
                    self.task_counter.setText("组进度: 0/0")

                self.refresh_needed.emit()
                self.update_api_balance()
            else:
                error_msg = result.get("message", "未知错误")
                self.result_preview.setText(f"生成失败: {error_msg}")
                self.task_counter.setText(f"组进度: 0/0")

            self.progress_bar.setValue(100)
        except Exception as e:
            self.result_preview.setText(f"处理结果时出错: {str(e)}")
            self.task_counter.setText("组进度: 0/0")
            self.progress_bar.setValue(100)

    def extract_full_content(self, res: Dict) -> str:
        """从API响应中提取完整内容 - 适配后端数据结构"""
        # 直接使用API返回的数据
        content_lines = []

        # 提取具体文案
        content_text = res.get("具体文案", "")
        if content_text:
            content_lines.append(content_text)

        # 如果有其他字段，也一并显示
        for key, value in res.items():
            if key not in ["具体文案", "性格", "年龄性别", "文案类型", "审查状态", "拒绝原因"] and value:
                content_lines.append(f"{key}: {value}")

        return "\n".join(content_lines) if content_lines else "无具体文案"

    def format_content(self, item: Dict) -> str:
        """格式化内容显示 - 适配后端数据结构"""
        content_type = item.get("文案类型", "未知类型")
        content = item.get("具体文案", "无具体文案")

        if content_type == "旁白":
            return f"旁白: {content}"
        elif content_type == "对话":
            return f"对话: {content}"
        else:
            return f"{content_type}: {content}"

    def handle_prompt_record_created(self, batch_id: str, count: int):
        """处理提示词记录创建成功事件"""
        self.status_message.emit(f"提示词记录已创建，批次ID: {batch_id}, 数量: {count}", 5000)

    def update_progress(self, value: int, current: int, total: int):
        self.progress_bar.setValue(value)
        # 修改为只显示组进度
        self.task_counter.setText(f"组进度: {current}/{total}")

    def generate_renshe_part(self, character_group: List[str], age_gender_list: List[str]) -> str:
        """生成人设描述部分"""
        descriptions = []
        used_keys = set()  # 跟踪已使用的键，避免重复

        # 处理所有可能的键组合
        keys_to_check = set()

        # 添加单个性格特性
        keys_to_check.update(character_group)

        # 添加单个年龄性别
        keys_to_check.update(age_gender_list)

        # 添加组合键 (性格+年龄性别)
        for trait in character_group:
            for age_gender in age_gender_list:
                # 创建组合键的两种形式
                key1 = f"{trait}的{age_gender}"  # 如 "热心的老年男性"
                key2 = f"{trait}{age_gender}"  # 如 "热心老年男性"
                keys_to_check.add(key1)
                keys_to_check.add(key2)

        # 为每个键查找预设描述
        for key in sorted(keys_to_check):
            # 如果键已使用过则跳过
            if key in used_keys:
                continue

            desc = self.preset_descriptions.get(key, "")
            if desc:
                descriptions.append(f"{key}: {desc}")
                used_keys.add(key)  # 标记为已使用

        # 组装完整的人设描述
        if descriptions:
            return "npc人设描述:\n" + "\n".join(descriptions)
        else:
            return "npc人设描述: 未提供详细人设描述"

    def generate_fujia_part(self, character_group: List[str], age_gender_list: List[str]) -> str:
        """生成附加提示词部分 - 从预设提示词表中提取值"""
        # 使用与generate_renshe_part相同的逻辑获取所有可能的键
        keys_to_check = set()
        keys_to_check.update(character_group)
        keys_to_check.update(age_gender_list)
        for trait in character_group:
            for age_gender in age_gender_list:
                # 创建组合键的两种形式
                key1 = f"{trait}的{age_gender}"  # 如 "热心的老年男性"
                key2 = f"{trait}{age_gender}"  # 如 "热心老年男性"
                keys_to_check.add(key1)
                keys_to_check.add(key2)

        # 收集所有找到的值
        extra_prompts = []
        for key in sorted(keys_to_check):
            desc = self.preset_descriptions.get(key, "")
            if desc and desc not in extra_prompts:  # 避免重复
                extra_prompts.append(desc)

        return "\n".join(extra_prompts) if extra_prompts else ""

    def build_prompt(self, scene: str, ren_she_part: str, fu_jia_part: str) -> str:
        """构建完整提示词"""
        prompt = self.prompt_framework
        prompt = prompt.replace("{qingjing}", scene)
        prompt = prompt.replace("{renshe}", ren_she_part)
        prompt = prompt.replace("{fujia}", fu_jia_part)
        return prompt


# ====================
# 生成标签页实现
# ====================
class GenerateTab(BaseGenerateTab):
    """文案生成标签页实现"""

    def __init__(self):
        super().__init__()
        self.desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        # 新增：初始化时创建默认Excel文件
        self.create_default_excel_files()
        # 新增以下行，初始化group_prompts属性
        self.group_prompts = {}  # 用于存储分组提示词

    def create_default_excel_files(self):
        """在桌面创建默认的Excel表格文件"""
        # 创建提示词框架表
        framework_path = os.path.join(self.desktop_path, "提示词框架.xlsx")
        if not os.path.exists(framework_path):
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "提示词框架"
                # 添加默认的提示词框架内容
                default_framework = [
                    "请根据以下情景和要求，生成NPC对话文案",
                    "情景: {qingjing}",
                    "要求:",
                    "{renshe}",
                    "附加要求:",
                    "{fujia}",
                    "请按照以下CSV格式输出:",
                    "性格,年龄性别,文案类型,具体文案"
                ]
                for i, line in enumerate(default_framework, 1):
                    ws.cell(row=i, column=1, value=line)
                wb.save(framework_path)
                print(f"已创建提示词框架文件: {framework_path}")
            except Exception as e:
                print(f"创建提示词框架文件失败: {str(e)}")

        # 创建预设提示词表
        preset_path = os.path.join(self.desktop_path, "预设提示词.xlsx")
        if not os.path.exists(preset_path):
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "预设提示词"
                # 添加表头
                headers = ["能级-亲和键", "能级-亲和值", "", "年龄-性别键", "年龄-性别值"]
                for col_idx, header in enumerate(headers, 1):
                    ws.cell(row=1, column=col_idx, value=header)

                # 添加一些默认的预设值
                default_presets = [
                    ["热心", "热情助人，乐于分享", "", "老年男性", "慈祥的长者，经验丰富"],
                    ["活泼", "充满活力，喜欢交流", "", "幼年女性", "天真可爱，充满好奇心"],
                    ["稳重", "沉着冷静，思虑周全", "", "中年男性", "成熟稳重，值得信赖"],
                    ["温婉", "温柔体贴，善解人意", "", "青年女性", "举止优雅，言语温和"]
                ]

                for row_idx, preset in enumerate(default_presets, 2):
                    for col_idx, value in enumerate(preset, 1):
                        ws.cell(row=row_idx, column=col_idx, value=value)

                wb.save(preset_path)
                print(f"已创建预设提示词文件: {preset_path}")
            except Exception as e:
                print(f"创建预设提示词文件失败: {str(e)}")

    def init_ui(self):
        """初始化UI布局"""
        super().init_ui()

        # 在底部添加按钮布局
        bottom_layout = QHBoxLayout()

        # 添加"打开提示词框架表"按钮
        self.open_framework_btn = UIUtils.create_button(
            "打开提示词框架表", "#1E90FF", self.open_framework_excel)
        bottom_layout.addWidget(self.open_framework_btn)

        # 添加"打开预设提示词表"按钮
        self.open_preset_btn = UIUtils.create_button(
            "打开预设提示词表", "#1E90FF", self.open_preset_excel)
        bottom_layout.addWidget(self.open_preset_btn)

        # 添加"刷新"按钮
        self.refresh_btn = UIUtils.create_button(
            "刷新", "#32CD32", self.refresh_excels)
        bottom_layout.addWidget(self.refresh_btn)

        bottom_layout.addStretch()  # 添加弹性空间使按钮居左

        # 将按钮布局添加到主布局
        self.layout().addLayout(bottom_layout)

    def open_framework_excel(self):
        """打开提示词框架表"""
        excel_path = os.path.join(self.desktop_path, "提示词框架.xlsx")
        self.open_excel_file(excel_path)

    def open_preset_excel(self):
        """打开预设提示词表"""
        excel_path = os.path.join(self.desktop_path, "预设提示词.xlsx")
        self.open_excel_file(excel_path)

    def open_excel_file(self, file_path):
        """打开Excel文件"""
        try:
            if os.path.exists(file_path):
                # 跨平台打开文件
                if sys.platform == "win32":
                    os.startfile(file_path)
                elif sys.platform == "darwin":  # macOS
                    subprocess.call(("open", file_path))
                else:  # Linux
                    subprocess.call(("xdg-open", file_path))
            else:
                QMessageBox.warning(
                    self,
                    "文件不存在",
                    f"文件不存在: {file_path}\n请确保文件已创建在桌面上。"
                )
        except Exception as e:
            QMessageBox.critical(
                self,
                "打开文件失败",
                f"无法打开文件: {file_path}\n错误: {str(e)}"
            )

    def refresh_excels(self):
        """刷新读取两个Excel表的内容"""
        try:
            # 重新初始化提示词资源 - 分别调用两个初始化方法
            self.init_prompt_framework()  # 重新加载提示词框架
            self.init_preset_descriptions()  # 重新加载预设提示词

            # 更新提示词预览
            self.update_prompt_preview()

            QMessageBox.information(
                self,
                "刷新成功",
                "提示词框架表和预设提示词表已重新加载！"
            )
        except Exception as e:
            QMessageBox.critical(
                self,
                "刷新失败",
                f"重新加载Excel表失败: {str(e)}"
            )

    def update_prompt_preview(self) -> str:
        """更新提示词预览内容 - 优化分组显示"""
        scene = self.scene_input.toPlainText().strip()
        if not scene:
            scene = "请输入对话情景..."

        mode = self.preset_mode_combo.currentIndex()
        prompt_groups = []  # 存储各组提示词

        # 模式0: 性别/年龄预设
        if mode == 0:
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                # 为每个年龄性别组创建独立的人设描述
                ren_she_part = f"npc人设描述:\n"
                for trait in AppConstants.CHARACTER_TRAITS:
                    ren_she_part += f"{trait}的{age_gender_type}\n"

                # 生成附加提示词部分
                fu_jia_part = self.generate_fujia_part(
                    AppConstants.CHARACTER_TRAITS,
                    [age_gender_type]
                )

                # 构建完整提示词并添加到组中
                prompt = self.build_prompt(scene, ren_she_part, fu_jia_part)
                prompt_groups.append((f"{age_gender_type}组", prompt))

        # 模式1: 性格/特性预设
        elif mode == 1:
            for trait in AppConstants.CHARACTER_TRAITS:
                ren_she_part = f"npc人设描述:\n"
                for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                    ren_she_part += f"{trait}的{age_gender_type}\n"

                # 生成附加提示词部分
                fu_jia_part = self.generate_fujia_part(
                    [trait],
                    AppConstants.AGE_GENDER_TYPES
                )

                # 构建完整提示词
                prompt = self.build_prompt(scene, ren_she_part, fu_jia_part)
                group_name = f"{trait}组"
                prompt_groups.append((group_name, prompt))
                self.group_prompts[group_name] = prompt

        # 模式2: 遍历生成预设
        elif mode == 2:
            # 正面人设组
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                ren_she_part = f"npc人设描述:\n"
                for trait in AppConstants.POSITIVE_TRAITS:
                    ren_she_part += f"{trait}的{age_gender_type}\n"

                # 生成附加提示词部分
                fu_jia_part = self.generate_fujia_part(
                    AppConstants.POSITIVE_TRAITS,
                    [age_gender_type]
                )

                # 构建完整提示词
                prompt = self.build_prompt(scene, ren_she_part, fu_jia_part)
                group_name = f"{age_gender_type}正面组"
                prompt_groups.append((group_name, prompt))
                self.group_prompts[group_name] = prompt

            # 负面人设组
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                ren_she_part = f"npc人设描述:\n"
                for trait in AppConstants.NEGATIVE_TRAITS:
                    ren_she_part += f"{trait}的{age_gender_type}\n"

                # 生成附加提示词部分
                fu_jia_part = self.generate_fujia_part(
                    AppConstants.NEGATIVE_TRAITS,
                    [age_gender_type]
                )

                # 构建完整提示词
                prompt = self.build_prompt(scene, ren_she_part, fu_jia_part)
                group_name = f"{age_gender_type}负面组"
                prompt_groups.append((group_name, prompt))
                self.group_prompts[group_name] = prompt

        # 模式3: 自定义模式
        elif mode == 3:
            custom_text = self.custom_input.toPlainText().strip()
            if not custom_text:
                # 显示默认提示
                prompt_groups.append(("自定义模式", "请输入自定义人设描述..."))
            else:
                # 按行分组
                lines = custom_text.split('\n')
                groups = {}

                # 按"的"前面的部分分组
                for line in lines:
                    line = line.strip()
                    if not line:
                        continue

                    parts = line.split('的')
                    if len(parts) >= 2:
                        group_key = parts[0].strip()
                        if group_key not in groups:
                            groups[group_key] = []
                        groups[group_key].append(line)

                # 为每个组创建独立的人设描述
                for group_name, group_lines in groups.items():
                    ren_she_part = f"npc人设描述:\n"
                    ren_she_part += "\n".join(group_lines)

                    # 提取性格和年龄性别用于生成附加提示词
                    char_traits = []
                    age_genders = []
                    for line in group_lines:
                        parts = line.split('的')
                        if len(parts) >= 2:
                            char_traits.append(parts[0].strip())
                            age_genders.append(parts[1].strip())

                    fu_jia_part = self.generate_fujia_part(char_traits, age_genders)

                    # 构建完整提示词
                    prompt = self.build_prompt(scene, ren_she_part, fu_jia_part)
                    group_name_display = f"{group_name}组"
                    prompt_groups.append((group_name_display, prompt))
                    self.group_prompts[group_name_display] = prompt

        # 组合所有组的提示词用于显示
        full_prompt = ""
        for group_name, prompt in prompt_groups:
            full_prompt += f"=== {group_name} ===\n{prompt}\n\n"

        self.prompt_preview.setText(full_prompt.strip())
        self.prompt_preview_content = full_prompt.strip()
        return full_prompt.strip()

    # 在GenerateTab类中优化生成逻辑
    def generate_prompt(self):
        """执行文案生成 - 优化按组生成逻辑"""
        scene = self.scene_input.toPlainText().strip()
        if not scene:
            QMessageBox.warning(self, "输入错误", "请输入对话情景")
            return

        # 检查服务器连接
        if not BaseAPIClient._check_server_connection():
            QMessageBox.critical(self, "连接失败", f"无法连接到服务器 {BaseAPIClient.SERVER_URL}")
            return

        # 获取当前提示词内容
        prompt_content = self.update_prompt_preview()

        # 获取当前选择的参数
        mode = self.preset_mode_combo.currentIndex()
        task_groups = []  # 分组任务列表
        expected_count = 0  # 预期生成数量

        # 模式0: 性别/年龄预设
        if mode == 0:
            expected_count = len(AppConstants.AGE_GENDER_TYPES) * len(AppConstants.CHARACTER_TRAITS)
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                group_tasks = []
                for trait in AppConstants.CHARACTER_TRAITS:
                    group_tasks.append({
                        "scene": scene,
                        "character_trait": trait,
                        "age_gender": age_gender_type,
                        "temperature": self.current_temperature,
                    })

                # 获取该组的提示词预览
                group_prompt = ""
                groups = [g.strip() for g in prompt_content.split("===") if g.strip()]
                for i in range(0, len(groups), 2):
                    if i + 1 < len(groups):
                        group_name = groups[i]
                        prompt = groups[i + 1]
                        if age_gender_type in group_name:
                            group_prompt = prompt
                            break

                task_groups.append({
                    "group_name": f"{age_gender_type}组",
                    "prompt": group_prompt,
                    "tasks": group_tasks
                })

        # 模式1: 性格/特性预设
        elif mode == 1:
            expected_count = len(AppConstants.CHARACTER_TRAITS) * len(AppConstants.AGE_GENDER_TYPES)
            for trait in AppConstants.CHARACTER_TRAITS:
                group_tasks = []
                for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                    group_tasks.append({
                        "scene": scene,
                        "character_trait": trait,
                        "age_gender": age_gender_type,
                        "temperature": self.current_temperature,
                    })

                # 获取该组的提示词
                group_name = f"{trait}组"
                group_prompt = self.group_prompts.get(group_name, "")

                task_groups.append({
                    "group_name": group_name,
                    "prompt": group_prompt,
                    "tasks": group_tasks
                })

        # 模式2: 遍历生成预设
        elif mode == 2:
            expected_count = len(AppConstants.AGE_GENDER_TYPES) * len(AppConstants.POSITIVE_TRAITS) + \
                             len(AppConstants.AGE_GENDER_TYPES) * len(AppConstants.NEGATIVE_TRAITS)
            # 正面人设
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                group_tasks = []
                for trait in AppConstants.POSITIVE_TRAITS:
                    group_tasks.append({
                        "scene": scene,
                        "character_trait": trait,
                        "age_gender": age_gender_type,
                        "temperature": self.current_temperature,
                    })

                # 获取该组的提示词
                group_name = f"{age_gender_type}正面组"
                group_prompt = self.group_prompts.get(group_name, "")

                task_groups.append({
                    "group_name": group_name,
                    "prompt": group_prompt,
                    "tasks": group_tasks
                })

            # 负面人设
            for age_gender_type in AppConstants.AGE_GENDER_TYPES:
                group_tasks = []
                for trait in AppConstants.NEGATIVE_TRAITS:
                    group_tasks.append({
                        "scene": scene,
                        "character_trait": trait,
                        "age_gender": age_gender_type,
                        "temperature": self.current_temperature,
                    })

                # 获取该组的提示词
                group_name = f"{age_gender_type}负面组"
                group_prompt = self.group_prompts.get(group_name, "")

                task_groups.append({
                    "group_name": group_name,
                    "prompt": group_prompt,
                    "tasks": group_tasks
                })

        # 模式3: 自定义模式
        elif mode == 3:
            custom_text = self.custom_input.toPlainText().strip()
            if not custom_text:
                QMessageBox.warning(self, "输入错误", "请输入自定义人设描述")
                return

            # 计算自定义模式下的预期数量
            lines = custom_text.split('\n')
            groups = {}

            # 按"的"前面的部分分组
            for line in lines:
                line = line.strip()
                if not line:
                    continue

                parts = line.split('的')
                if len(parts) >= 2:
                    group_key = parts[0].strip()
                    if group_key not in groups:
                        groups[group_key] = []
                    groups[group_key].append(line)

            # 计算总任务数
            for group_name, group_lines in groups.items():
                expected_count += len(group_lines)

            # 为每个组创建任务
            for group_name, group_lines in groups.items():
                group_tasks = []

                for line in group_lines:
                    parts = line.split('的')
                    if len(parts) >= 2:
                        char_trait = parts[0].strip()
                        age_gender = parts[1].strip()

                        group_tasks.append({
                            "scene": scene,
                            "character_trait": char_trait,
                            "age_gender": age_gender,
                            "temperature": self.current_temperature,
                        })

                # 获取该组的提示词
                group_name_display = f"{group_name}组"
                group_prompt = self.group_prompts.get(group_name_display, "")

                task_groups.append({
                    "group_name": group_name_display,
                    "prompt": group_prompt,
                    "tasks": group_tasks
                })

        if not task_groups:
            QMessageBox.warning(self, "输入错误", "没有可生成的任务")
            return

        # 计算总任务数
        total_tasks = sum(len(group["tasks"]) for group in task_groups)
        if total_tasks == 0:
            QMessageBox.warning(self, "输入错误", "没有可生成的任务")
            return

        # 显示生成中的提示
        self.result_preview.clear()
        self.result_preview.append(f"正在生成文案，预期生成 {expected_count} 条，请稍候...")
        self.progress_bar.setValue(0)
        self.task_counter.setText(f"任务: 0/{total_tasks}")

        # 获取当前选择的模式名称
        mode_names = ["性别/年龄预设", "性格/特性预设", "遍历生成预设", "自定义模式"]
        traverse_order = mode_names[mode] if mode < len(mode_names) else "未知"

        # 创建并启动生成线程
        self.generator_thread = GenerateThread(task_groups, self.concurrency, expected_count)
        self.generator_thread.traverse_order = traverse_order  # 存储遍历顺序
        self.generator_thread.prompt_preview_content = prompt_content  # 存储提示词内容

        # 弹出批次名称输入对话框
        batch_name_dialog = BatchNameDialog(self.generator_thread.batch_id, self)
        if batch_name_dialog.exec_() == QDialog.Accepted:
            batch_name = batch_name_dialog.get_batch_name()
            if batch_name:
                self.generator_thread.set_batch_name(batch_name)

            # 连接信号和槽
            self.generator_thread.progress_updated.connect(self.update_progress)
            self.generator_thread.result_ready.connect(self.handle_generation_result)
            self.generator_thread.prompt_record_created.connect(self.handle_prompt_record_created)

            # 启动生成线程
            self.generator_thread.start()
        else:
            # 用户取消了批次命名，不启动生成
            self.result_preview.append("用户取消了生成操作")


# ====================
# 审查标签页
# ====================
class ReviewTab(QWidget):
    """人工审查标签页，用于审核生成的文案"""

    def __init__(self):
        super().__init__()
        self.current_page = 1  # 当前页码(保留变量以保持逻辑兼容)
        self.page_size = 1000  # 增大每页显示数量以显示所有内容
        self.total_pages = 1  # 总页数(固定为1)
        self.current_text_id = None  # 当前选中的文案ID
        self.pending_operations = {}  # 存储待处理操作 {text_id: operation}
        self.last_refresh_time = 0  # 记录上次刷新时间
        self.current_batch_id = ""  # 当前选中的批次ID
        self.init_ui()  # 初始化UI

    def init_ui(self):
        """初始化UI布局"""
        main_layout = QVBoxLayout()
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(5, 5, 5, 5)

        # 顶部控制区
        top_layout = QHBoxLayout()

        # 批次ID选择下拉框
        batch_layout = QHBoxLayout()
        batch_layout.addWidget(QLabel("选择批次:"))
        self.batch_combo = QComboBox()
        self.batch_combo.setMinimumWidth(200)
        self.batch_combo.setStyleSheet("""
            QComboBox {
                padding: 3px;
                min-width: 200px;
            }
            QComboBox QAbstractItemView {
                min-width: 250px;
            }
        """)
        self.batch_combo.currentIndexChanged.connect(self.on_batch_changed)
        batch_layout.addWidget(self.batch_combo)
        main_layout.addLayout(batch_layout)

        # 刷新按钮
        self.refresh_btn = UIUtils.create_button("刷新", "#1E90FF", self.force_refresh)
        top_layout.addWidget(self.refresh_btn)
        top_layout.addStretch()

        # 状态标签
        self.status_label = QLabel("就绪")
        self.status_label.setAlignment(Qt.AlignRight)
        top_layout.addWidget(self.status_label)
        main_layout.addLayout(top_layout)

        # 移除搜索区域

        # 列表表头 - 新增"文案类型"列
        header_widget = QWidget()
        header_layout = QHBoxLayout(header_widget)
        header_layout.setContentsMargins(5, 5, 5, 5)
        header_layout.setSpacing(5)

        # 批次列
        batch_header = QLabel("批次")
        batch_header.setAlignment(Qt.AlignCenter)
        batch_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(batch_header, 2)

        # 人设提示词列
        prompt_header = QLabel("人设提示词")
        prompt_header.setAlignment(Qt.AlignCenter)
        prompt_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(prompt_header, 2)

        # 文案类型列
        type_header = QLabel("文案类型")
        type_header.setAlignment(Qt.AlignCenter)
        type_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(type_header, 2)

        # 文案内容列
        content_header = QLabel("文案内容")
        content_header.setAlignment(Qt.AlignCenter)
        content_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(content_header, 4)

        # 状态列
        status_header = QLabel("状态")
        status_header.setAlignment(Qt.AlignCenter)
        status_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(status_header, 2)

        # 操作列
        action_header = QLabel("操作")
        action_header.setAlignment(Qt.AlignCenter)
        action_header.setStyleSheet("font-weight: bold; background-color: #f0f0f0; padding: 5px;")
        header_layout.addWidget(action_header, 3)

        main_layout.addWidget(header_widget)

        # 文案列表 - 使用QScrollArea实现滚动显示所有内容
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        scroll_content = QWidget()
        self.text_layout = QVBoxLayout(scroll_content)
        self.text_layout.setSpacing(3)
        scroll_area.setWidget(scroll_content)
        main_layout.addWidget(scroll_area)

        # 移除翻页控制

        # 拒绝原因输入框
        reject_reason_layout = QHBoxLayout()
        reject_reason_layout.addWidget(QLabel("拒绝原因(可选):"))
        self.reject_reason_input = QLineEdit()
        self.reject_reason_input.setPlaceholderText("输入拒绝原因(可选)...")
        reject_reason_layout.addWidget(self.reject_reason_input)
        main_layout.addLayout(reject_reason_layout)

        # 一键操作按钮
        action_layout = QHBoxLayout()
        self.apply_all_btn = UIUtils.create_button("一键执行选中操作", "#32CD32", self.apply_pending_operations)
        self.apply_all_btn.setEnabled(False)
        self.clear_all_btn = UIUtils.create_button("清空所有选中", "#FF4500", self.clear_pending_operations)
        self.clear_all_btn.setEnabled(False)
        action_layout.addWidget(self.apply_all_btn)
        action_layout.addWidget(self.clear_all_btn)
        action_layout.addStretch()  # 添加弹性空间使按钮靠左
        main_layout.addLayout(action_layout)

        self.setLayout(main_layout)

        # 设置定时器，每30秒自动刷新一次
        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.auto_refresh)
        self.refresh_timer.start(30000)  # 30秒

        # 初始加载数据
        self.load_batch_ids()

    def load_batch_ids(self):
        """加载所有批次ID - 从后端API获取（包含批次名称）"""
        self.status_label.setText("正在加载批次列表...")
        QApplication.processEvents()

        # 检查服务器连接
        if not BaseAPIClient._check_server_connection():
            QMessageBox.critical(self, "连接失败", f"无法连接到服务器 {BaseAPIClient.SERVER_URL}")
            self.status_label.setText("连接失败")
            return

        try:
            # 调用API获取批次ID列表（包含批次名称）
            result = ManageAPIClient.get_batch_ids(table_name="合格文案")

            if result.get("status") == "success":
                batch_info = result.get("batch_ids", [])

                if not batch_info:
                    self.status_label.setText("没有可用的批次ID")
                    self.batch_combo.clear()
                    self.batch_combo.addItem("无可用批次")
                    return

                # 添加"全部批次"选项
                self.batch_combo.clear()
                self.batch_combo.addItem("全部批次", "")  # 使用空字符串表示全部批次

                # 按批次ID排序 - 新批次在前
                def sort_key(batch_item):
                    try:
                        batch_id = batch_item["id"]
                        # 解析批次ID格式：YYYYMMDD-NNN
                        parts = batch_id.split('-')
                        if len(parts) == 2:
                            date_part = int(parts[0])  # YYYYMMDD
                            seq_part = int(parts[1])  # NNN
                            return (date_part, seq_part)
                        return (0, 0)
                    except:
                        return (0, 0)

                batch_info.sort(key=sort_key, reverse=True)

                # 添加实际的批次ID和名称
                for batch in batch_info:
                    batch_id = batch["id"]
                    display_name = batch.get("display_name", batch_id)
                    self.batch_combo.addItem(display_name, batch_id)

                # 默认选中"全部批次"
                self.batch_combo.setCurrentIndex(0)
                self.status_label.setText(f"加载完成，共{len(batch_info)}个批次")

                # 加载默认批次的数据
                self.load_pending_texts()
            else:
                error_msg = result.get("message", "未知错误")
                self.status_label.setText(f"加载失败: {error_msg}")
                QMessageBox.warning(self, "加载失败", error_msg)

                # 添加错误状态选项
                self.batch_combo.clear()
                self.batch_combo.addItem("加载失败 - 点击刷新")

        except Exception as e:
            self.status_label.setText(f"加载失败: {str(e)}")
            QMessageBox.critical(self, "加载失败", f"加载批次ID时出错: {str(e)}")

            # 添加错误状态选项
            self.batch_combo.clear()
            self.batch_combo.addItem("加载失败 - 点击刷新")

    def on_batch_changed(self, index):
        """当选择的批次变化时 - 确保页面刷新"""
        # 获取当前选择的批次ID（使用itemData获取存储的数据）
        new_batch_id = self.batch_combo.itemData(index)

        # 只有当批次ID真正改变时才刷新，避免重复刷新
        if new_batch_id != self.current_batch_id:
            self.current_batch_id = new_batch_id
            self.current_page = 1
            # 强制刷新并确保UI更新
            self.load_pending_texts(force=True)
            # 显式处理事件队列，确保UI及时更新
            QApplication.processEvents()

    def force_refresh(self):
        """强制刷新数据"""
        self.status_label.setText("正在刷新...")
        QApplication.processEvents()
        # 先刷新批次列表，再刷新当前批次的数据
        self.load_batch_ids()

    def auto_refresh(self):
        """自动刷新数据"""
        if time.time() - self.last_refresh_time > 30:  # 确保至少30秒间隔
            self.force_refresh()

    def load_pending_texts(self, force=False):
        """加载待审查文案列表 - 使用批次ID筛选"""
        # 检查时间间隔，避免频繁刷新
        current_time = time.time()
        if not force and current_time - self.last_refresh_time < 2:
            return

        self.last_refresh_time = current_time

        # 获取当前选择的批次ID
        current_index = self.batch_combo.currentIndex()
        batch_id = self.batch_combo.itemData(current_index) if current_index >= 0 else ""

        # 显示加载状态
        if batch_id:
            self.status_label.setText(f"正在加载批次: {batch_id}...")
        else:
            self.status_label.setText("正在加载全部文案...")
        QApplication.processEvents()

        # 清空现有内容
        while self.text_layout.count():
            item = self.text_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

        # 检查服务器连接
        if not BaseAPIClient._check_server_connection():
            QMessageBox.critical(self, "连接失败", f"无法连接到服务器 {BaseAPIClient.SERVER_URL}")
            no_conn_label = QLabel("无法连接到服务器，请检查网络")
            self.text_layout.addWidget(no_conn_label)
            self.status_label.setText("连接失败")
            return

        try:
            # 调用API获取合格文案表的数据 - 使用批次ID参数，获取所有数据
            result = ManageAPIClient.get_texts_by_table(
                table_name="合格文案",
                page=self.current_page,
                page_size=self.page_size,  # 使用大页码获取所有内容
                group_id=batch_id if batch_id else None
            )

            if result.get("status") != "success":
                QMessageBox.warning(self, "加载失败", result.get("message", "未知错误"))
                error_label = QLabel("加载失败，请查看日志")
                self.text_layout.addWidget(error_label)
                self.status_label.setText("加载失败")
                return

            texts = result.get("data", [])
            total_count = result.get("total", 0)

            if not texts:
                no_data_msg = "没有待审核文案"
                if batch_id:
                    no_data_msg = f"批次 {batch_id} 中没有待审核文案"
                no_data_label = QLabel(no_data_msg)
                self.text_layout.addWidget(no_data_label)
                self.status_label.setText(no_data_msg)
                return

            # 添加文案到列表
            for text in texts:
                widget = self.create_text_item_widget(text)
                # 添加分隔线
                line = QFrame()
                line.setFrameShape(QFrame.HLine)
                line.setFrameShadow(QFrame.Sunken)
                self.text_layout.addWidget(widget)
                self.text_layout.addWidget(line)

            # 添加一个伸缩项，使内容顶部对齐
            self.text_layout.addStretch()

            # 更新状态标签
            if batch_id:
                self.status_label.setText(f"已加载批次: {batch_id} ({len(texts)}条)")
            else:
                self.status_label.setText(f"已加载全部文案 ({len(texts)}条)")

        except Exception as e:
            error_label = QLabel(f"加载失败: {str(e)}")
            self.text_layout.addWidget(error_label)
            self.status_label.setText(f"加载失败: {str(e)}")

    def create_text_item_widget(self, text: Dict) -> QWidget:
        """创建文案列表项控件 - 确保与表头对齐"""
        widget = QWidget()
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(5, 5, 5, 5)
        layout.setSpacing(5)

        # 批次信息
        batch_label = QLabel()
        batch_id = text.get('批次ID', '无批次信息')
        batch_label.setText(batch_id)
        batch_label.setWordWrap(True)
        batch_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        batch_label.setStyleSheet("padding: 5px;")
        layout.addWidget(batch_label, 2)

        # 人设提示词
        prompt_label = QLabel()
        trait = text.get('性格要求', '未知性格')
        age_gender = text.get('性别年龄要求', '未知年龄性别')
        prompt_text = f"{trait} {age_gender}"
        prompt_label.setText(prompt_text)
        prompt_label.setWordWrap(True)
        prompt_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        prompt_label.setStyleSheet("padding: 5px;")
        layout.addWidget(prompt_label, 3)

        # 文案类型 - 修改为居中对齐并设置固定宽度
        type_label = QLabel()
        text_type = text.get('文案类型', '未知类型')
        type_label.setText(text_type)
        type_label.setWordWrap(True)
        # 将对齐方式改为左对齐
        type_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        # 通过左侧内边距控制向左偏移量（可根据需要调整px值）
        type_label.setStyleSheet("""
            color: #2c3e50; 
            font-weight: 500; 
            padding-left: 10px;  # 左侧内边距，控制向左偏移
            padding-top: 5px;
            padding-bottom: 5px;
        """)
        # 保持宽度设置确保布局稳定
        type_label.setMinimumWidth(80)
        type_label.setMaximumWidth(120)
        layout.addWidget(type_label, 2)

        # 文案内容
        content_label = QLabel(text.get('文案内容', ''))
        content_label.setWordWrap(True)
        content_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        content_label.setStyleSheet("color: #555555; padding: 5px;")
        layout.addWidget(content_label, 4)

        # 状态标签
        status_label = QLabel("")
        status_label.setWordWrap(True)
        status_label.setAlignment(Qt.AlignCenter)
        status_label.setStyleSheet("padding: 5px;")
        layout.addWidget(status_label, 2)
        widget.status_label = status_label  # 保存引用
        widget.text_id = text['id']  # 保存text_id便于查找

        # 操作按钮区域
        btn_widget = QWidget()
        btn_layout = QHBoxLayout(btn_widget)
        btn_layout.setContentsMargins(0, 0, 0, 0)
        btn_layout.setSpacing(3)

        # 完美按钮
        perfect_btn = QPushButton("完美")
        perfect_btn.setFixedSize(45, 25)
        perfect_btn.setStyleSheet("""
            QPushButton {
                background-color: #228B22; 
                color: white; 
                border: none;
                border-radius: 3px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #1c7a1c;
            }
        """)
        perfect_btn.clicked.connect(lambda: self.set_pending_operation(text['id'], "perfect"))

        # 能用按钮
        approve_btn = QPushButton("能用")
        approve_btn.setFixedSize(45, 25)
        approve_btn.setStyleSheet("""
            QPushButton {
                background-color: #32CD32; 
                color: white; 
                border: none;
                border-radius: 3px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #2ab82a;
            }
        """)
        approve_btn.clicked.connect(lambda: self.set_pending_operation(text['id'], "usable"))

        # 微调按钮
        adjust_btn = QPushButton("微调")
        adjust_btn.setFixedSize(45, 25)
        adjust_btn.setStyleSheet("""
            QPushButton {
                background-color: #1E90FF; 
                color: white; 
                border: none;
                border-radius: 3px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #1a80e6;
            }
        """)
        adjust_btn.clicked.connect(lambda: self.set_pending_operation(text['id'], "adjust"))

        # 拒绝按钮
        reject_btn = QPushButton("拒绝")
        reject_btn.setFixedSize(45, 25)
        reject_btn.setStyleSheet("""
            QPushButton {
                background-color: #FF4500; 
                color: white; 
                border: none;
                border-radius: 3px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #e63c00;
            }
        """)
        reject_btn.clicked.connect(lambda: self.set_pending_operation(text['id'], "reject"))

        btn_layout.addWidget(perfect_btn)
        btn_layout.addWidget(approve_btn)
        btn_layout.addWidget(adjust_btn)
        btn_layout.addWidget(reject_btn)
        btn_layout.addStretch()

        layout.addWidget(btn_widget, 2)

        return widget

    def set_pending_operation(self, text_id: int, operation: str):
        """设置待处理操作"""
        # 设置操作状态
        status_map = {
            "perfect": "完美",
            "usable": "能用",
            "adjust": "需微调",
            "reject": "待拒绝"
        }
        self.pending_operations[text_id] = operation

        # 更新UI状态 - 直接更新状态标签
        self.update_operation_status(text_id, status_map.get(operation, ""))
        self.update_action_buttons()

        # 如果是拒绝操作，启用输入框但不强制要求
        if operation == "reject":
            self.reject_reason_input.setEnabled(True)
        else:
            self.reject_reason_input.setEnabled(False)

    def update_operation_status(self, text_id: int, status: str):
        """更新指定文案的状态显示"""
        # 遍历所有控件查找对应text_id的widget
        for i in range(self.text_layout.count()):
            item = self.text_layout.itemAt(i)
            widget = item.widget()
            if widget and hasattr(widget, 'text_id') and widget.text_id == text_id:
                if hasattr(widget, 'status_label'):
                    widget.status_label.setText(status)
                    # 设置状态文本颜色
                    if "完美" in status:
                        widget.status_label.setStyleSheet("color: #228B22; font-weight: bold; padding: 5px;")
                    elif "能用" in status:
                        widget.status_label.setStyleSheet("color: #32CD32; font-weight: bold; padding: 5px;")
                    elif "微调" in status:
                        widget.status_label.setStyleSheet("color: #1E90FF; font-weight: bold; padding: 5px;")
                    elif "拒绝" in status:
                        widget.status_label.setStyleSheet("color: #FF4500; font-weight: bold; padding: 5px;")
                return

    def update_action_buttons(self):
        """更新操作按钮状态"""
        has_pending = len(self.pending_operations) > 0
        self.apply_all_btn.setEnabled(has_pending)
        self.clear_all_btn.setEnabled(has_pending)

    def apply_pending_operations(self):
        """执行所有待处理操作"""
        if not self.pending_operations:
            QMessageBox.warning(self, "操作提示", "没有待处理的操作")
            return

        # 确认操作（不再检查拒绝原因）
        confirm_msg = f"确定要执行 {len(self.pending_operations)} 个待处理操作吗？"
        reply = QMessageBox.question(self, "确认操作", confirm_msg,
                                     QMessageBox.Yes | QMessageBox.No)
        if reply != QMessageBox.Yes:
            return

        # 执行操作
        success_count = 0
        for text_id, operation in self.pending_operations.items():
            reject_reason = self.reject_reason_input.text().strip() if operation == "reject" else ""

            # 调用API进行审核
            result = ReviewAPIClient.review_text(
                text_id=text_id,
                decision=operation,
                reject_reason=reject_reason
            )

            if result.get("status") == "success":
                success_count += 1

        # 显示结果
        QMessageBox.information(self, "操作完成",
                                f"成功执行 {success_count}/{len(self.pending_operations)} 个操作")

        # 清空待处理操作并刷新
        self.clear_pending_operations()
        # 操作完成后强制刷新数据
        self.force_refresh()

    def clear_pending_operations(self):
        """清空所有待处理操作"""
        # 清除所有状态显示
        for text_id in list(self.pending_operations.keys()):
            self.update_operation_status(text_id, "")

        # 清空操作字典
        self.pending_operations = {}

        # 重置UI状态
        self.reject_reason_input.clear()
        self.reject_reason_input.setEnabled(False)
        self.update_action_buttons()

    # 移除翻页相关方法
    def update_page_label(self):
        pass

    def prev_page(self):
        pass

    def next_page(self):
        pass

    # 移除搜索相关方法
    def search_texts(self):
        pass

    def review_text(self, text_id: int, decision: str):
        """审核文案"""
        reject_reason = self.reject_reason_input.text().strip() if decision == "reject" else ""
        # 不再检查拒绝原因是否为空

        # 调用API进行审核
        result = ReviewAPIClient.review_text(
            text_id=text_id,
            decision=decision,
            reject_reason=reject_reason
        )

        if result.get("status") == "success":
            QMessageBox.information(self, "成功", "审核操作已提交")
            # 审核后强制刷新数据
            self.force_refresh()
            self.reject_reason_input.clear()
        else:
            QMessageBox.warning(self, "错误", result.get("message", "审核操作失败"))


# ====================
# 编辑标签页
# ====================
class EditTab(QWidget):
    def __init__(self):
        super().__init__()
        self.current_table = "需要微调"
        self.current_page = 1
        self.page_size = AppConstants.DEFAULT_PAGE_SIZE
        self.total_pages = 1
        self.selected_ids = set()
        self.modified_texts = {}
        self.batch_ids = []
        self.batch_id_cache = {}
        self.status_label = QLabel("就绪")
        self.status_label.setAlignment(Qt.AlignRight)
        self.init_ui()

    def init_ui(self):
        main_layout = QVBoxLayout()
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(5, 5, 5, 5)

        # 顶部控制区
        top_layout = QHBoxLayout()

        # 表格选择
        self.table_combo = QComboBox()
        self.table_combo.addItems([
            "需要微调", "能用文案", "完美文案", "不合格文案"
        ])
        self.table_combo.currentTextChanged.connect(self.on_table_changed)
        top_layout.addWidget(QLabel("选择表:"))
        top_layout.addWidget(self.table_combo, 1)

        # 批次ID选择下拉框 - 优化样式和初始化
        self.batch_combo = QComboBox()
        self.batch_combo.setMinimumWidth(150)
        self.batch_combo.setStyleSheet("""
            QComboBox {
                padding: 2px;
                min-width: 150px;
            }
            QComboBox QAbstractItemView {
                min-width: 150px;
            }
        """)
        self.batch_combo.addItem("全部文案")  # 初始化默认项
        self.batch_combo.currentTextChanged.connect(self.on_batch_changed)
        top_layout.addWidget(QLabel("选择批次:"))
        top_layout.addWidget(self.batch_combo, 2)

        # 添加刷新按钮
        refresh_btn = UIUtils.create_button("刷新", "#1E90FF", self.load_table_data)
        top_layout.addWidget(refresh_btn)

        # 优化：添加状态标签到顶部布局
        top_layout.addWidget(self.status_label)

        main_layout.addLayout(top_layout)

        # 批量操作区域
        batch_layout = QHBoxLayout()

        # 全选/取消全选按钮
        self.select_all_btn = UIUtils.create_button("全选", "#1E90FF", self.toggle_select_all)
        batch_layout.addWidget(self.select_all_btn)

        # 移动下拉框
        batch_layout.addWidget(QLabel("批量移动到:"))
        self.batch_move_combo = QComboBox()
        batch_layout.addWidget(self.batch_move_combo, 2)

        # 批量移动按钮
        self.batch_move_btn = UIUtils.create_button("执行移动", "#32CD32", self.batch_move_texts)
        batch_layout.addWidget(self.batch_move_btn)

        # 添加批量保存按钮
        self.save_all_btn = UIUtils.create_button("批量保存", "#1E90FF", self.save_all_changes)
        batch_layout.addWidget(self.save_all_btn)
        self.save_all_btn.setEnabled(False)  # 初始不可用

        batch_layout.addStretch()
        main_layout.addLayout(batch_layout)

        # 文案列表
        self.text_list = QListWidget()
        self.text_list.setSelectionMode(QListWidget.SingleSelection)
        main_layout.addWidget(self.text_list)

        # 翻页控制
        page_layout = QHBoxLayout()
        self.prev_btn = UIUtils.create_button("上一页", "#1E90FF", self.prev_page)
        self.page_label = QLabel("1/1")
        self.next_btn = UIUtils.create_button("下一页", "#1E90FF", self.next_page)

        page_layout.addWidget(self.prev_btn)
        page_layout.addWidget(self.page_label)
        page_layout.addWidget(self.next_btn)
        main_layout.addLayout(page_layout)

        self.setLayout(main_layout)

        # 初始化数据
        self.update_move_combo()
        self.update_batch_move_combo()
        self.load_batch_ids_for_current_table()
        self.load_table_data()

    def load_batch_ids_for_current_table(self):
        """加载当前表中所有批次ID - 与人工审查界面一致的显示格式"""
        if not BaseAPIClient._check_server_connection():
            QMessageBox.critical(self, "连接失败", f"无法连接到服务器 {BaseAPIClient.SERVER_URL}")
            return

        # 显示加载状态
        self.batch_combo.clear()
        self.batch_combo.addItem("加载中...")
        self.batch_combo.setEnabled(False)
        QApplication.processEvents()

        try:
            # 调用API获取批次ID列表
            result = ManageAPIClient.get_batch_ids(table_name=self.current_table)

            if result.get("status") != "success":
                QMessageBox.warning(self, "加载失败", result.get("message", "未知错误"))
                self.batch_combo.clear()
                self.batch_combo.addItem("加载失败")
                self.batch_combo.setEnabled(False)
                return

            batch_ids = result.get("batch_ids", [])

            if not batch_ids:
                self.batch_combo.clear()
                self.batch_combo.addItem("无可用批次")
                self.batch_combo.setEnabled(False)
                return

            # 更新批次下拉框
            self.update_batch_combo(batch_ids)

        except Exception as e:
            QMessageBox.warning(self, "加载失败", f"加载批次ID失败: {str(e)}")
            self.batch_combo.clear()
            self.batch_combo.addItem("加载失败")
            self.batch_combo.setEnabled(False)

    def update_batch_combo(self, batch_ids):
        """更新批次下拉框 - 使用批次名(ID)格式"""
        old_text = self.batch_combo.currentText()
        self.batch_combo.clear()

        # 添加"全部文案"选项
        self.batch_combo.addItem("全部文案")
        self.batch_combo.setItemData(0, "")  # 全部文案对应的group_id为空

        # 添加批次ID，格式为"批次名(ID)"
        for batch in batch_ids:
            batch_id = batch["id"]
            display_text = batch.get("display_name", batch_id)
            self.batch_combo.addItem(display_text)
            self.batch_combo.setItemData(self.batch_combo.count() - 1, batch_id, Qt.UserRole)

        # 恢复之前选中的批次
        if old_text and old_text in [self.batch_combo.itemText(i) for i in range(1, self.batch_combo.count())]:
            index = self.batch_combo.findText(old_text)
            if index >= 0:
                self.batch_combo.setCurrentIndex(index)
        else:
            self.batch_combo.setCurrentIndex(0)  # 默认选中"全部文案"

        self.batch_combo.setEnabled(True)

    def on_batch_changed(self):
        """当选择的批次变化时重新加载数据"""
        # 获取当前选择的批次ID（使用itemData获取存储的数据）
        current_index = self.batch_combo.currentIndex()
        batch_id = self.batch_combo.itemData(current_index) if current_index >= 0 else ""

        self.current_page = 1
        # 更新状态标签
        if batch_id == "":
            self.status_label.setText(f"正在加载 {self.current_table} 表的全部文案...")
        else:
            self.status_label.setText(f"正在加载批次 {batch_id} 的文案...")
        QApplication.processEvents()

        self.load_table_data(group_id=batch_id)

    def create_text_item_widget(self, text: Dict) -> QWidget:
        """创建文案列表项控件，包含编辑功能（优化版）"""
        widget = QWidget()
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(5, 5, 5, 5)
        layout.setSpacing(5)

        # 选择框
        checkbox = QCheckBox()
        checkbox.stateChanged.connect(
            lambda state, tid=text['id']: self.toggle_text_selection(tid, state)
        )
        layout.addWidget(checkbox)

        # 批次ID信息
        batch_label = QLabel()
        batch_id = text.get('批次ID', '无批次信息')
        batch_text = f"批次: {batch_id}"
        batch_label.setText(batch_text)
        batch_label.setWordWrap(True)
        layout.addWidget(batch_label, 2)

        # 新增：文案类型
        type_label = QLabel()
        # 获取文案类型，默认为"未知"
        text_type = text.get('文案类型', '未知')
        # 确保只显示"旁白"或"对话"，其他情况显示"未知"
        if text_type not in ["旁白", "对话"]:
            text_type = "未知"
        type_label.setText(f"类型: {text_type}")
        type_label.setWordWrap(True)
        # 设置固定宽度以便内容对齐
        type_label.setMinimumWidth(80)
        layout.addWidget(type_label, 1)

        # 人设提示词
        prompt_label = QLabel()
        trait = text.get('性格要求', '未知性格')
        age_gender = text.get('性别年龄要求', '未知年龄性别')
        prompt_text = f"{trait} {age_gender}"
        prompt_label.setText(prompt_text)
        prompt_label.setWordWrap(True)
        layout.addWidget(prompt_label, 3)

        # 文案内容编辑框
        content_edit = QLineEdit()
        content = text.get('文案内容', '')
        content_edit.setText(content)
        content_edit.setPlaceholderText("编辑内容后按回车保存")

        # 设置编辑框属性
        content_edit.setProperty("text_id", text['id'])
        content_edit.setProperty("original_text", content)

        # 连接信号 - 修改为按下回车时保存
        content_edit.returnPressed.connect(
            lambda: self.save_text(text['id'])
        )
        content_edit.textChanged.connect(self.on_text_changed)
        layout.addWidget(content_edit, 5)

        # 保存按钮
        save_btn = UIUtils.create_button("保存", "#1E90FF",
                                         lambda: self.save_text(text['id']))
        save_btn.setFixedWidth(60)
        layout.addWidget(save_btn)

        # 删除按钮
        delete_btn = UIUtils.create_button("删除", "#FF4500",
                                           lambda: self.delete_text(text['id']))
        delete_btn.setFixedWidth(60)
        layout.addWidget(delete_btn)

        return widget

    def on_text_changed(self, text):
        """当文案内容变化时更新状态"""
        editor = self.sender()
        if not editor:
            return

        text_id = editor.property("text_id")
        original_text = editor.property("original_text")

        # 检查内容是否有变化
        if text != original_text:
            self.modified_texts[text_id] = text
            # 设置背景色提示已修改
            editor.setStyleSheet("background-color: #FFFACD;")
        else:
            if text_id in self.modified_texts:
                del self.modified_texts[text_id]
            editor.setStyleSheet("")

        # 更新全部保存按钮状态
        self.save_all_btn.setEnabled(len(self.modified_texts) > 0)

    def load_table_data(self, group_id=None):
        """加载表格数据，可选的group_id筛选"""
        # 获取当前选择的批次名称（用于显示状态）
        selected_batch = self.batch_combo.currentText()

        loading_msg = f"正在加载 {self.current_table} 表的数据..."
        if selected_batch and selected_batch != "全部文案":
            loading_msg = f"正在加载批次 {selected_batch} 的数据..."
        self.status_label.setText(loading_msg)
        QApplication.processEvents()

        try:
            result = ManageAPIClient.get_texts_by_table(
                table_name=self.current_table,
                page=self.current_page,
                page_size=self.page_size,
                group_id=group_id  # 传递group_id参数
            )

            if result.get("status") != "success":
                QMessageBox.warning(self, "加载失败", result.get("message", "未知错误"))
                self.text_list.addItem("加载失败，请查看日志")
                self.status_label.setText("加载失败")
                return

            texts = result.get("data", [])
            total_count = result.get("total", 0)
            self.total_pages = max(1, (total_count + self.page_size - 1) // self.page_size)
            self.update_page_label()

            self.text_list.clear()
            self.selected_ids.clear()
            self.modified_texts.clear()
            self.save_all_btn.setEnabled(False)

            if not texts:
                no_data_msg = f"表 {self.current_table} 中没有数据"
                if selected_batch and selected_batch != "全部文案":
                    no_data_msg = f"批次 {selected_batch} 中没有数据"
                self.text_list.addItem(no_data_msg)
                self.status_label.setText(no_data_msg)
                return

            for text in texts:
                widget = self.create_text_item_widget(text)
                item = QListWidgetItem()
                item.setSizeHint(widget.sizeHint())
                item.setData(Qt.UserRole, text)
                self.text_list.addItem(item)
                self.text_list.setItemWidget(item, widget)

            success_msg = f"成功加载 {len(texts)} 条记录"
            if selected_batch and selected_batch != "全部文案":
                success_msg = f"成功加载批次 {selected_batch} 的 {len(texts)} 条记录"
            self.status_label.setText(success_msg)

        except Exception as e:
            self.text_list.addItem(f"加载失败: {str(e)}")
            self.status_label.setText(f"加载失败: {str(e)}")

    def toggle_text_selection(self, text_id: int, state: int):
        """切换文案选择状态"""
        if state == Qt.Checked:
            self.selected_ids.add(text_id)
        else:
            self.selected_ids.discard(text_id)

        # 更新批量操作按钮状态
        self.update_batch_buttons()

    def toggle_select_all(self):
        """全选/取消全选所有文案"""
        if self.select_all_btn.text() == "全选":
            # 全选
            for i in range(self.text_list.count()):
                item = self.text_list.item(i)
                widget = self.text_list.itemWidget(item)
                if widget:
                    checkbox = widget.findChild(QCheckBox)
                    if checkbox and not checkbox.isChecked():
                        checkbox.setChecked(True)
            self.select_all_btn.setText("取消全选")
        else:
            # 取消全选
            for i in range(self.text_list.count()):
                item = self.text_list.item(i)
                widget = self.text_list.itemWidget(item)
                if widget:
                    checkbox = widget.findChild(QCheckBox)
                    if checkbox and checkbox.isChecked():
                        checkbox.setChecked(False)
            self.select_all_btn.setText("全选")

    def update_batch_buttons(self):
        """更新批量操作按钮状态"""
        has_selection = len(self.selected_ids) > 0
        self.batch_move_btn.setEnabled(has_selection)

    def on_table_changed(self, table_name: str):
        """当选择的表改变时重新加载数据"""
        self.current_table = table_name
        self.current_page = 1
        self.selected_ids.clear()

        # 显示加载状态
        # 优化：使用status_label代替status_bar
        self.status_label.setText(f"正在加载 {table_name} 表的批次信息...")
        QApplication.processEvents()

        self.load_batch_ids_for_current_table()
        self.load_table_data()
        self.update_move_combo()
        self.update_batch_move_combo()
        self.select_all_btn.setText("全选")

        # 优化：使用status_label代替status_bar
        self.status_label.setText(f"已切换到 {table_name} 表")

    def update_page_label(self):
        """更新页码标签"""
        self.page_label.setText(f"第 {self.current_page} 页 / 共 {self.total_pages} 页")
        self.prev_btn.setEnabled(self.current_page > 1)
        self.next_btn.setEnabled(self.current_page < self.total_pages)

    def prev_page(self):
        """上一页"""
        if self.current_page > 1:
            self.current_page -= 1
            self.load_table_data()

    def next_page(self):
        """下一页"""
        if self.current_page < self.total_pages:
            self.current_page += 1
            self.load_table_data()

    def update_move_combo(self):
        """更新移动下拉框选项"""
        self.batch_move_combo.clear()

        # 根据当前表确定可移动到的目标表
        if self.current_table == "需要微调":
            self.batch_move_combo.addItems(["能用文案", "完美文案", "不合格文案"])
        elif self.current_table == "能用文案":
            self.batch_move_combo.addItems(["完美文案", "需要微调", "不合格文案"])
        elif self.current_table == "完美文案":
            self.batch_move_combo.addItems(["能用文案", "需要微调", "不合格文案"])
        elif self.current_table == "不合格文案":
            self.batch_move_combo.addItems(["需要微调", "能用文案", "完美文案"])
        else:
            self.batch_move_combo.addItems(["需要微调", "能用文案", "完美文案", "不合格文案"])

    def update_batch_move_combo(self):
        """更新批量移动下拉框选项（与单个移动相同）"""
        self.update_move_combo()

    def batch_move_texts(self):
        """批量移动文案"""
        if not self.selected_ids:
            QMessageBox.warning(self, "警告", "请先选择要移动的文案")
            return

        target_table = self.batch_move_combo.currentText()
        if not target_table:
            QMessageBox.warning(self, "警告", "请选择目标表")
            return

        if target_table == self.current_table:
            QMessageBox.warning(self, "警告", "不能移动到当前表")
            return

        reply = QMessageBox.question(
            self, "确认移动",
            f"确定要将选中的 {len(self.selected_ids)} 条文案从 {self.current_table} 移动到 {target_table} 吗?",
            QMessageBox.Yes | QMessageBox.No
        )

        if reply != QMessageBox.Yes:
            return

        # 执行批量移动
        success_count = 0
        for text_id in list(self.selected_ids):
            result = ManageAPIClient.move_text(
                source_table=self.current_table,
                text_id=text_id,
                target_table=target_table
            )

            if result.get("status") == "success":
                success_count += 1

        # 显示结果并刷新
        QMessageBox.information(
            self, "移动完成",
            f"成功移动 {success_count}/{len(self.selected_ids)} 条文案"
        )
        self.load_table_data()

    def save_text(self, text_id: int):
        """保存单个文案修改"""
        # 找到对应的列表项
        for i in range(self.text_list.count()):
            item = self.text_list.item(i)
            widget = self.text_list.itemWidget(item)
            if widget:
                # 获取编辑框内容
                content_edit = widget.findChild(QLineEdit)
                if content_edit and content_edit.property("text_id") == text_id:
                    new_content = content_edit.text().strip()

                    # 调用API更新文案
                    result = ManageAPIClient.update_text(
                        table_name=self.current_table,
                        text_id=text_id,
                        new_content=new_content
                    )

                    if result.get("status") == "success":
                        QMessageBox.information(self, "成功", "文案已更新")
                        # 更新原始文本属性
                        content_edit.setProperty("original_text", new_content)
                        content_edit.setStyleSheet("")
                        # 从修改记录中移除
                        if text_id in self.modified_texts:
                            del self.modified_texts[text_id]
                        # 更新按钮状态
                        self.save_all_btn.setEnabled(len(self.modified_texts) > 0)
                    else:
                        QMessageBox.warning(self, "错误", result.get("message", "更新失败"))
                    return

    def save_all_changes(self):
        """保存所有修改过的文案"""
        if not self.modified_texts:
            QMessageBox.information(self, "提示", "没有需要保存的修改")
            return

        # 确认操作
        confirm_msg = f"确定要保存 {len(self.modified_texts)} 条文案的修改吗？"
        reply = QMessageBox.question(self, "确认保存", confirm_msg,
                                     QMessageBox.Yes | QMessageBox.No)
        if reply != QMessageBox.Yes:
            return

        # 保存前禁用窗口，避免用户操作
        self.setEnabled(False)
        QApplication.setOverrideCursor(Qt.WaitCursor)

        success_count = 0
        errors = []

        # 保存所有修改
        for text_id, new_content in self.modified_texts.items():
            result = ManageAPIClient.update_text(
                table_name=self.current_table,
                text_id=text_id,
                new_content=new_content
            )

            if result.get("status") == "success":
                success_count += 1
                # 更新编辑框的原始文本属性
                for i in range(self.text_list.count()):
                    item = self.text_list.item(i)
                    widget = self.text_list.itemWidget(item)
                    if widget:
                        content_edit = widget.findChild(QLineEdit)
                        if content_edit and content_edit.property("text_id") == text_id:
                            content_edit.setProperty("original_text", new_content)
                            content_edit.setStyleSheet("")
            else:
                errors.append(f"文案 {text_id}: {result.get('message', '保存失败')}")

        # 清空修改记录
        self.modified_texts.clear()

        # 恢复UI状态
        self.setEnabled(True)
        QApplication.restoreOverrideCursor()

        # 显示结果
        if errors:
            error_msg = "\n".join(errors)
            QMessageBox.warning(self, "保存结果",
                                f"成功保存 {success_count} 条文案，失败 {len(errors)} 条:\n\n{error_msg}")
        else:
            QMessageBox.information(self, "保存成功",
                                    f"所有 {success_count} 条文案已成功保存！")

        # 更新按钮状态
        self.save_all_btn.setEnabled(False)

    def delete_text(self, text_id: int):
        """删除文案（实际移动到'不合格文案'表）"""
        reply = QMessageBox.question(
            self, "确认删除",
            f"确定要将文案 {text_id} 移动到'不合格文案'表吗?",
            QMessageBox.Yes | QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            # 调用API将文案移动到"不合格文案"表
            result = ManageAPIClient.move_text(
                source_table=self.current_table,
                text_id=text_id,
                target_table="不合格文案"
            )

            if result.get("status") == "success":
                QMessageBox.information(self, "成功", "文案已移动到'不合格文案'表")
                self.load_table_data()
            else:
                QMessageBox.warning(self, "错误", result.get("message", "操作失败"))


# ====================
# 批次信息浏览标签页
# ====================
class BatchInfoTab(QWidget):
    """批次信息浏览标签页，显示批次详情和统计信息"""

    def __init__(self):
        super().__init__()
        self.batch_ids = []
        self.batch_names = {}
        self.current_batch_id = None
        self.init_ui()
        self.load_batch_data()

    def init_ui(self):
        """初始化UI布局"""
        main_layout = QHBoxLayout()  # 改为水平布局
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(5, 5, 5, 5)

        # 左侧批次列表
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)  # 减少边距

        left_layout.addWidget(QLabel("批次列表:"))
        self.batch_list = QListWidget()
        self.batch_list.currentItemChanged.connect(self.on_batch_selected)
        left_layout.addWidget(self.batch_list, 1)  # 添加拉伸因子使列表占据更多空间

        # 下载按钮布局
        download_layout = QHBoxLayout()

        # 下载运行中数据库按钮
        self.download_wip_btn = UIUtils.create_button(
            "下载运行中数据库", "#1E90FF", self.download_wip_database)
        download_layout.addWidget(self.download_wip_btn)

        # 下载成品数据库按钮
        self.download_final_btn = UIUtils.create_button(
            "下载成品数据库", "#32CD32", self.download_final_database)
        download_layout.addWidget(self.download_final_btn)

        left_layout.addLayout(download_layout)

        # 刷新按钮
        self.refresh_btn = UIUtils.create_button("刷新批次列表", "#1E90FF", self.load_batch_data)
        left_layout.addWidget(self.refresh_btn)
        left_layout.setStretch(1, 1)  # 设置批次列表的拉伸因子

        left_widget.setMaximumWidth(300)  # 限制左侧宽度
        main_layout.addWidget(left_widget)

        # 右侧详细信息
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)  # 减少边距

        # 创建滚动区域以适应大量内容
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        scroll_content = QWidget()
        self.detail_layout = QVBoxLayout(scroll_content)
        self.detail_layout.setSpacing(8)  # 减少组件间距
        scroll_area.setWidget(scroll_content)
        right_layout.addWidget(scroll_area)

        main_layout.addWidget(right_widget, 1)  # 右侧占据剩余空间
        self.setLayout(main_layout)

        # 初始化详细信息区域
        self.init_detail_area()

    def download_wip_database(self):
        """下载运行中数据库"""
        self.download_database('wip')

    def download_final_database(self):
        """下载成品数据库"""
        self.download_database('final')

    def download_database(self, db_type):
        """下载数据库文件"""
        if not self.current_batch_id:
            QMessageBox.warning(self, "警告", "请先选择一个批次")
            return

        try:
            # 构建下载URL
            url = f"{BaseAPIClient.SERVER_URL}/api/download_database?type={db_type}&batch_id={self.current_batch_id}"

            # 弹出文件保存对话框
            file_ext = "db"
            file_name = f"{'运行中' if db_type == 'wip' else '最终成品'}数据库_{self.current_batch_id}.{file_ext}"

            file_path, _ = QFileDialog.getSaveFileName(
                self, "保存数据库文件", file_name, f"Database Files (*.{file_ext})")

            if not file_path:
                return  # 用户取消了保存

            # 下载文件
            response = requests.get(url, stream=True)
            response.raise_for_status()

            # 保存文件
            with open(file_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)

            QMessageBox.information(self, "成功", f"数据库已保存到: {file_path}")

        except Exception as e:
            QMessageBox.critical(self, "错误", f"下载数据库失败: {str(e)}")

    def init_detail_area(self):
        """初始化详细信息显示区域"""
        # 清空现有内容
        while self.detail_layout.count():
            item = self.detail_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

        # 添加提示信息
        hint_label = QLabel("请从左侧选择一个批次查看详细信息")
        hint_label.setAlignment(Qt.AlignCenter)
        hint_label.setStyleSheet("font-size: 16px; color: #666; margin: 20px;")
        self.detail_layout.addWidget(hint_label)
        self.detail_layout.addStretch()

    def load_batch_data(self):
        """加载批次数据"""
        # 获取批次ID列表
        result = ManageAPIClient.get_batch_ids(table_name="合格文案")
        if result.get("status") == "success":
            self.batch_ids = result.get("batch_ids", [])
            self.update_batch_list()
        else:
            QMessageBox.warning(self, "加载失败", result.get("message", "获取批次ID失败"))

        # 获取批次名称
        result = ManageAPIClient.get_batch_names()
        if result.get("status") == "success":
            self.batch_names = result.get("data", {})
        else:
            QMessageBox.warning(self, "加载失败", result.get("message", "获取批次名称失败"))

    def update_batch_list(self):
        """更新批次列表"""
        self.batch_list.clear()

        # 按日期排序批次ID（最新的在前面）
        sorted_batch_ids = sorted(
            self.batch_ids,
            key=lambda x: (x.get("id", "").split("-")[0] if isinstance(x, dict) else x.split("-")[0]),
            reverse=True
        )

        for batch in sorted_batch_ids:
            if isinstance(batch, dict):
                batch_id = batch.get("id", "")
                batch_name = batch.get("name", "")
            else:
                batch_id = batch
                batch_name = self.batch_names.get(batch_id, "")

            # 显示格式：批次名（批次ID）
            display_text = f"{batch_name} ({batch_id})" if batch_name else batch_id
            item = QListWidgetItem(display_text)
            item.setData(Qt.UserRole, batch_id)  # 存储批次ID
            self.batch_list.addItem(item)

    def on_batch_selected(self, current, previous):
        """当选择批次时加载详细信息"""
        if not current:
            return

        batch_id = current.data(Qt.UserRole)
        if not batch_id:
            return

        self.current_batch_id = batch_id
        self.load_batch_info(batch_id)

    # 在BatchInfoTab类中添加统计文案类型的方法
    def load_batch_info(self, batch_id):
        """加载批次详细信息并统计文案类型，优化数据获取方式"""
        # 清空现有内容
        while self.detail_layout.count():
            item = self.detail_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

        # 显示加载状态
        loading_label = QLabel("正在加载批次信息和统计数据...")
        loading_label.setAlignment(Qt.AlignCenter)
        self.detail_layout.addWidget(loading_label)
        QApplication.processEvents()

        try:
            # 1. 获取批次基本信息
            response = requests.get(f"{BaseAPIClient.SERVER_URL}/api/batch_info/{batch_id}")
            if response.status_code != 200:
                self.show_error(f"获取批次信息失败: {response.text}")
                return

            result = response.json()
            if result.get("status") != "success":
                self.show_error(result.get("message", "获取批次信息失败"))
                return

            batch_data = result.get("data", {})

            # 2. 使用新的批量统计API获取所有表的统计数据
            stats_response = requests.get(f"{BaseAPIClient.SERVER_URL}/api/batch_statistics/{batch_id}")
            if stats_response.status_code == 200:
                stats_result = stats_response.json()
                if stats_result.get("status") == "success":
                    statistics = stats_result.get("data", {})

                    # 计算总数量
                    total_count = sum(stats.get('total', 0) for stats in statistics.values())
                    narration_count = sum(stats.get('narration', 0) for stats in statistics.values())
                    dialogue_count = sum(stats.get('dialogue', 0) for stats in statistics.values())

                    # 显示批次信息和统计结果
                    self.display_batch_info(batch_data, total_count, narration_count, dialogue_count, statistics)
                    return

            # 3. 如果新API不可用，使用原有方式
            tables = ["合格文案", "不合格文案", "能用文案", "完美文案", "需要微调"]
            all_texts = []
            text_type_stats = {
                "合格文案": {"total": 0, "narration": 0, "dialogue": 0},
                "不合格文案": {"total": 0, "narration": 0, "dialogue": 0},
                "能用文案": {"total": 0, "narration": 0, "dialogue": 0},
                "完美文案": {"total": 0, "narration": 0, "dialogue": 0},
                "需要微调": {"total": 0, "narration": 0, "dialogue": 0}
            }

            for table in tables:
                # 调用API获取该表中该批次的所有文案
                text_result = ManageAPIClient.get_texts_by_table(
                    table_name=table,
                    group_id=batch_id,
                    page=1,
                    page_size=10000  # 足够大的页码获取所有内容
                )

                if text_result.get("status") == "success":
                    texts = text_result.get("data", [])
                    all_texts.extend(texts)

                    # 统计当前类型的文案数量及其中的旁白和对话数量
                    total = len(texts)
                    narration = sum(1 for text in texts if text.get("文案类型") == "旁白")
                    dialogue = sum(1 for text in texts if text.get("文案类型") == "对话")  # 直接统计对话数量

                    text_type_stats[table]["total"] = total
                    text_type_stats[table]["narration"] = narration
                    text_type_stats[table]["dialogue"] = dialogue

            # 3. 统计总旁白和对话数量
            narration_count = sum(1 for text in all_texts if text.get("文案类型") == "旁白")
            dialogue_count = sum(1 for text in all_texts if text.get("文案类型") == "对话")  # 直接统计对话数量
            total_count = len(all_texts)

            # 4. 显示批次信息和统计结果
            self.display_batch_info(batch_data, total_count, narration_count, dialogue_count, text_type_stats)

        except Exception as e:
            self.show_error(f"加载批次信息失败: {str(e)}")

    def display_batch_info(self, data, total_count, narration_count, dialogue_count, text_type_stats):
        """显示批次详细信息，优化统计信息布局，使右侧内容更靠右"""
        # 批次基本信息（保持不变）
        info_group = QGroupBox("批次基本信息")
        info_layout = QFormLayout()
        info_layout.setLabelAlignment(Qt.AlignRight)
        info_layout.setVerticalSpacing(8)

        fields = [
            ("批次ID", data.get("batch_id", "")),
            ("生成时间", data.get("create_time", "")),
            ("批次名称", data.get("batch_name", "未命名")),
            ("遍历顺序", data.get("traverse_order", "未知")),
            ("情景描述", data.get("scenario", "无情景描述")),
        ]

        for label, value in fields:
            value_label = QLabel(value)
            value_label.setWordWrap(True)
            value_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
            info_layout.addRow(f"{label}:", value_label)

        info_group.setLayout(info_layout)
        self.detail_layout.addWidget(info_group)

        # 统计信息（优化布局，使右侧内容更靠右）
        stats_group = QGroupBox("文案统计信息")
        main_stats_layout = QHBoxLayout()  # 主布局分为左右两部分

        # 左侧统计
        left_stats_layout = QFormLayout()
        left_stats_layout.setLabelAlignment(Qt.AlignRight)
        left_stats_layout.setVerticalSpacing(12)

        left_stats_layout.addRow("总数量:", QLabel(str(total_count)))
        left_stats_layout.addRow("旁白数量:", QLabel(str(narration_count)))
        left_stats_layout.addRow("对话数量:", QLabel(str(dialogue_count)))

        # 为左侧布局添加容器，限制最大宽度，让右侧有更多空间
        left_container = QWidget()
        left_container.setMaximumWidth(200)  # 限制左侧最大宽度
        left_container.setLayout(left_stats_layout)

        # 右侧统计
        right_stats_layout = QVBoxLayout()
        # 设置右侧布局的对齐方式为右对齐
        right_stats_layout.setAlignment(Qt.AlignRight | Qt.AlignTop)
        # 增加右侧布局的左外边距，使其更靠右
        right_stats_layout.setContentsMargins(100, 0, 20, 0)

        # 定义要显示的四个文案类型
        text_types = ["能用文案", "完美文案", "需要微调", "不合格文案"]

        for text_type in text_types:
            # 为每个文案类型创建一行水平布局
            row_layout = QHBoxLayout()
            row_layout.setSpacing(25)  # 增加项目间距
            row_layout.setAlignment(Qt.AlignRight)  # 行内元素右对齐

            # 文案类型标签
            type_label = QLabel(f"{text_type}:")
            type_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            type_label.setFixedWidth(100)  # 固定宽度，确保对齐

            # 总数
            total_label = QLabel(f"总数: {text_type_stats[text_type]['total']}")
            total_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            # 旁白数量
            narration_label = QLabel(f"旁白: {text_type_stats[text_type]['narration']}")
            narration_label.setStyleSheet("color: #2c3e50;")
            narration_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            # 对话数量
            dialogue_label = QLabel(f"对话: {text_type_stats[text_type]['dialogue']}")
            dialogue_label.setStyleSheet("color: #000000;")
            dialogue_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            # 添加到行布局
            row_layout.addWidget(type_label)
            row_layout.addWidget(total_label)
            row_layout.addWidget(narration_label)
            row_layout.addWidget(dialogue_label)

            # 添加到右侧统计布局
            right_stats_layout.addLayout(row_layout)

        right_stats_layout.addStretch()  # 底部留白

        # 将左右布局添加到主统计布局，调整比例
        main_stats_layout.addWidget(left_container, 1)
        main_stats_layout.addLayout(right_stats_layout, 3)  # 右侧占比更大，更靠右

        stats_group.setLayout(main_stats_layout)
        self.detail_layout.addWidget(stats_group)

        # 提示词内容（保持不变）
        prompt_group = QGroupBox("提示词内容")
        prompt_layout = QVBoxLayout()
        prompt_layout.setContentsMargins(5, 5, 5, 5)

        prompt_content = QTextEdit()
        prompt_content.setPlainText(data.get("prompt_content", "无提示词内容"))
        prompt_content.setReadOnly(True)
        prompt_content.setStyleSheet("margin-top: 2px;")
        prompt_layout.addWidget(prompt_content, 1)

        prompt_group.setLayout(prompt_layout)
        self.detail_layout.addWidget(prompt_group, 1)

    def show_error(self, message):
        """显示错误信息"""
        error_label = QLabel(f"错误: {message}")
        error_label.setStyleSheet("color: red;")
        error_label.setAlignment(Qt.AlignCenter)
        self.detail_layout.addWidget(error_label)

# ====================
# 主窗口
# ====================
class MainWindow(QMainWindow):
    """应用程序主窗口"""

    def __init__(self, server_url: str):
        super().__init__()
        self.server_url = server_url
        BaseAPIClient.SERVER_URL = server_url
        self.init_ui()

    def init_ui(self):
        """初始化UI布局"""
        self.setWindowTitle(f"修仙世界NPC文案生成工具 - 服务器: {self.server_url}")
        self.setGeometry(100, 100, 1200, 800)

        self.gen_tab = GenerateTab()
        self.review_tab = ReviewTab()
        self.edit_tab = EditTab()
        self.batch_info_tab = BatchInfoTab()

        self.status_bar = self.statusBar()
        self.status_bar.showMessage(f"已连接服务器: {self.server_url}")

        self.gen_tab.status_message.connect(self.status_bar.showMessage)

        self.tabs = QTabWidget()
        self.tabs.addTab(self.gen_tab, "文案生成")
        self.tabs.addTab(self.review_tab, "人工审查")
        self.tabs.addTab(self.edit_tab, "文案编辑")
        self.tabs.addTab(self.batch_info_tab, "批次信息")

        self.setCentralWidget(self.tabs)

        config_btn = QPushButton("服务器配置")
        config_btn.clicked.connect(self.show_config_dialog)
        self.status_bar.addPermanentWidget(config_btn)

        api_key_btn = QPushButton("API密钥配置")
        api_key_btn.clicked.connect(self.show_api_key_dialog)
        self.status_bar.addPermanentWidget(api_key_btn)

    def show_config_dialog(self):
        """显示服务器配置对话框"""
        dialog = ServerConfigDialog(self)
        if dialog.exec_() == QDialog.Accepted:
            new_url = dialog.get_server_url()
            if new_url:
                if NetworkUtils.check_server_connection(new_url):
                    BaseAPIClient.SERVER_URL = new_url
                    self.server_url = new_url
                    self.setWindowTitle(f"修仙世界NPC文案生成工具 - 服务器: {self.server_url}")
                    self.status_bar.showMessage(f"已切换到服务器: {self.server_url}")
                    QMessageBox.information(self, "配置成功", f"已连接到新服务器: {self.server_url}")
                else:
                    QMessageBox.warning(self, "连接失败", f"无法连接到服务器: {new_url}")

    def show_api_key_dialog(self):
        """显示API密钥配置对话框"""
        dialog = APIConfigDialog(self)
        if dialog.exec_() == QDialog.Accepted:
            api_key = dialog.get_api_key()
            if api_key:
                result = ConfigAPIClient.set_api_key(api_key)
                if result.get("status") == "success":
                    QMessageBox.information(self, "成功", "API密钥已设置")
                else:
                    QMessageBox.warning(self, "失败", result.get("message", "设置API密钥失败"))


# ====================
# 应用入口
# ====================
if __name__ == "__main__":
    sys.excepthook = lambda exc_type, exc_value, exc_traceback: print(
        f"未捕获的异常:\n{''.join(traceback.format_exception(exc_type, exc_value, exc_traceback))}"
    )

    app = QApplication(sys.argv)

    config_file = "server_config.json"
    server_url = ""

    try:
        if os.path.exists(config_file):
            with open(config_file, "r", encoding="utf-8") as f:
                config = json.load(f)
                ip = config.get("ip", "")
                port = config.get("port", str(AppConstants.DEFAULT_PORT))
                if ip and port:
                    server_url = f"http://{ip}:{port}"
                    if not NetworkUtils.check_server_connection(server_url):
                        server_url = ""
    except:
        pass

    if not server_url:
        config_dialog = ServerConfigDialog()
        if config_dialog.exec_() == QDialog.Accepted:
            server_url = config_dialog.get_server_url()
        else:
            sys.exit(0)

    if not server_url:
        QMessageBox.critical(None, "配置错误", "未提供有效的服务器地址")
        sys.exit(1)

    BaseAPIClient.SERVER_URL = server_url
    window = MainWindow(server_url)
    window.show()
    sys.exit(app.exec_())