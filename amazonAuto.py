from hmac import new
import keyword
import requests
from playwright.sync_api import sync_playwright
import time
import configparser
import os
from openpyxl import load_workbook
from concurrent.futures import ThreadPoolExecutor
import logging
import traceback
import random
import tkinter as tk
from tkinter import ttk
import datetime
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QPalette, QColor
import sys
from PyQt5.QtWidgets import QFileDialog

# 配置日志记录
# 获取当前日期作为日志文件名
log_filename = f'app_{datetime.datetime.now().strftime("%Y%m%d")}.log'

logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_filename, encoding='utf-8'),
        logging.StreamHandler()
    ]
)

def closeWindow(browserId):
    logging.info(f"正在关闭浏览器: {browserId}")
    url = "http://local.adspower.net:50325/api/v1/browser/stop"
    params = {
        "user_id": browserId
    }
    try:
        response = requests.get(url, params=params)
        logging.info(f"浏览器 {browserId} 关闭成功")
    except Exception as e:
        logging.error(f"关闭浏览器 {browserId} 失败: {str(e)}")
        raise
def save_config(keywords_list, window_ids, execution_time,concurrent_num):
    """保存配置到文件"""
    config = configparser.ConfigParser()
    config['Settings'] = {
        'keywords': ','.join(keywords_list),
        'window_ids': ','.join(window_ids),
        'execution_time': str(execution_time),
        'concurrent_num': str(concurrent_num)
    }
    with open('amazon_config.ini', 'w', encoding='utf-8') as f:
        config.write(f)

def load_config():
    """从文件加载配置"""
    config = configparser.ConfigParser()
    try:
        config.read('amazon_config.ini', encoding='utf-8')
        keywords = config['Settings'].get('keywords', '').split(',')
        window_ids = config['Settings'].get('window_ids', '').split(',')
        execution_time = config['Settings'].get('execution_time', '3600')
        concurrent_num = config['Settings'].get('concurrent_num', '1')  # 添加多开窗口数量参数
        
        # 清理空值
        keywords = [k for k in keywords if k]
        window_ids = [w for w in window_ids if w]
        
        return keywords, window_ids, execution_time,concurrent_num
    except:
        return [], [], '3600'
def get_groups():
    """从API获取分组列表"""
    try:
        response = requests.get("http://local.adspower.net:50325/api/v1/group/list", params={"page_size": 2000})
        if response.status_code == 200:
            data = response.json()
            print(data)
            if data.get("code") == 0:
                return [{"id": item["group_id"], "name": item["group_name"]} for item in data["data"]["list"]]
        return []
    except Exception as e:
        logging.error(f"获取分组失败: {str(e)}")
        return []

def get_window_ids(group_id=None):
    """从API获取窗口ID列表"""
    try:
        params = {"page_size": 100}
        if group_id:
            params["group_id"] = group_id
        
        response = requests.get("http://local.adspower.net:50325/api/v1/user/list", params=params)
        if response.status_code == 200:
            data = response.json()
            if data.get("code") == 0:
                return [(item["user_id"], item.get("name", "")) for item in data["data"]["list"]]
        return []
    except Exception as e:
        logging.error(f"获取窗口ID失败: {str(e)}")
        return []

def on_group_change(*args):
    """当分组选择改变时更新窗口列表"""
    selected_group = group_combobox.get()
    group_id = next((g["id"] for g in groups if g["name"] == selected_group), None)
    update_window_ids(group_id)

def get_search_keywords():
    from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
                                QLabel, QLineEdit, QListWidget, QComboBox, QCheckBox, QScrollArea, 
                                QPushButton, QFrame, QButtonGroup, QRadioButton)
    # 加载已保存的配置
    saved_keywords, saved_window_ids, saved_execution_time, concurrent_num = load_config()
    
    class ConfigWindow(QMainWindow):
        def __init__(self):
            super().__init__()
            self.keywords_list = saved_keywords.copy()
            self.asin_list = []  # 新增ASIN列表
            self.window_ids = saved_window_ids.copy()
            self.execution_time = saved_execution_time
            self.concurrent_num = concurrent_num
            self.all_checkboxes = []
            self.current_mode = 'keywords'  # 默认为关键词模式
            self.initUI()
        def select_asin_file(self):
            file_path, _ = QFileDialog.getOpenFileName(
                self,
                "选择ASIN文件",
                "",
                "Excel Files (*.xlsx *.xls);;All Files (*)"
            )
            if file_path:
                self.file_path_label.setText(file_path)
                return file_path
            return None
        def initUI(self):
            # 保持原有的样式设置...
            self.setWindowTitle('配置')
            self.setStyleSheet("""
                QMainWindow {
                    background-color: #f0f0f0;
                }
                QLabel {
                    font-size: 14px;
                    color: #333;
                }
                QLineEdit {
                    padding: 8px;
                    border: 1px solid #ccc;
                    border-radius: 4px;
                    background-color: white;
                }
                QPushButton {
                    padding: 10px 20px;
                    background-color: #4a90e2;
                    color: white;
                    border: none;
                    border-radius: 4px;
                }
                QPushButton:hover {
                    background-color: #357abd;
                }
                QListWidget {
                    border: 1px solid #ccc;
                    border-radius: 4px;
                    background-color: white;
                }
                QComboBox {
                    padding: 8px;
                    border: 1px solid #ccc;
                    border-radius: 4px;
                    background-color: white;
                }
                QCheckBox {
                    spacing: 8px;
                }
                QRadioButton {
                    font-size: 14px;
                    color: #333;
                    padding: 5px;
                }
            """)
            
            central_widget = QWidget()
            self.setCentralWidget(central_widget)
            layout = QVBoxLayout(central_widget)
            layout.setSpacing(15)
            layout.setContentsMargins(20, 20, 20, 20)
            
            # 添加模式选择按钮组
            mode_group = QButtonGroup(self)
            mode_layout = QHBoxLayout()
            
            self.keywords_radio = QRadioButton("养号模式")
            self.asin_radio = QRadioButton("加购模式")
            self.keywords_radio.setChecked(True)
            
            mode_group.addButton(self.keywords_radio)
            mode_group.addButton(self.asin_radio)
            
            mode_layout.addWidget(self.keywords_radio)
            mode_layout.addWidget(self.asin_radio)
            
            # 连接模式切换信号
            self.keywords_radio.toggled.connect(self.on_mode_change)
            
            # 创建关键词输入区域
            self.keywords_widget = QWidget()
            keywords_layout = QVBoxLayout(self.keywords_widget)
            
            self.keywords_label = QLabel("请输入搜索关键词(用英文逗号分隔):")
            self.keyword_input = QLineEdit()
            self.keyword_input.textChanged.connect(self.update_keywords)
            self.keywords_list_widget = QListWidget()
            
            keywords_layout.addWidget(self.keywords_label)
            keywords_layout.addWidget(self.keyword_input)
            keywords_layout.addWidget(self.keywords_list_widget)
            
            # 创建ASIN文件输入区域
            self.asin_widget = QWidget()
            asin_layout = QVBoxLayout(self.asin_widget)
            
            asin_label = QLabel("请选择ASIN文件:")
            self.file_button = QPushButton("选择文件")
            
            # 从配置文件中读取上次保存的文件路径
            config = configparser.ConfigParser()
            try:
                config.read('amazon_config.ini', encoding='utf-8')
                last_file_path = config['Settings'].get('asin_file_path', '')
            except:
                last_file_path = ''
            
            # 设置文件选择按钮点击事件
            def select_and_save_file():
                file_path = self.select_asin_file()
                if file_path:
                    # 保存文件路径到配置
                    config = configparser.ConfigParser()
                    try:
                        config.read('amazon_config.ini', encoding='utf-8')
                    except:
                        config['Settings'] = {}
                    config['Settings']['asin_file_path'] = file_path
                    with open('amazon_config.ini', 'w', encoding='utf-8') as f:
                        config.write(f)
            
            self.file_button.clicked.connect(select_and_save_file)
            
            # 如果有上次保存的文件路径，显示出来
            if last_file_path:
                self.file_path_label = QLabel(last_file_path)
            else:
                self.file_path_label = QLabel("未选择文件")
            # 添加文件选择对话框
            
            self.asin_list_widget = QListWidget()
            
            asin_layout.addWidget(asin_label)
            asin_layout.addWidget(self.file_button)
            asin_layout.addWidget(self.file_path_label)
            asin_layout.addWidget(self.asin_list_widget)
            
            # 初始状态下隐藏ASIN输入区域
            self.asin_widget.hide()
            
            # 其他UI组件保持不变...
            group_layout = QHBoxLayout()
            self.group_label = QLabel("选择分组:")
            self.group_combo = QComboBox()
            groups = get_groups()
            self.group_combo.addItem("全部")
            self.group_combo.addItems([g["name"] for g in groups])
            self.group_combo.currentTextChanged.connect(self.on_group_change)
            group_layout.addWidget(self.group_label)
            group_layout.addWidget(self.group_combo)
            
            select_all_layout = QHBoxLayout()
            self.select_all_btn = QPushButton("全选")
            self.select_all_btn.clicked.connect(self.toggle_select_all)
            select_all_layout.addWidget(self.select_all_btn)
            
            scroll_area = QScrollArea()
            scroll_area.setWidgetResizable(True)
            self.window_list_widget = QWidget()
            self.window_list_layout = QVBoxLayout(self.window_list_widget)
            scroll_area.setWidget(self.window_list_widget)
            scroll_area.setMinimumHeight(200)
            
            time_layout = QHBoxLayout()
            time_label = QLabel("请输入执行时间(分钟):")
            self.time_input = QLineEdit(self.execution_time)
            time_layout.addWidget(time_label)
            time_layout.addWidget(self.time_input)
            
            concurrent_layout = QHBoxLayout()
            concurrent_label = QLabel("请输入多开数量:")
            self.concurrent_input = QLineEdit(str(self.concurrent_num))
            concurrent_layout.addWidget(concurrent_label)
            concurrent_layout.addWidget(self.concurrent_input)
            
            confirm_btn = QPushButton("确认")
            confirm_btn.clicked.connect(self.confirm)
            
            # 添加所有组件到主布局
            layout.addLayout(mode_layout)
            layout.addWidget(self.keywords_widget)
            layout.addWidget(self.asin_widget)
            layout.addLayout(group_layout)
            layout.addLayout(select_all_layout)
            layout.addWidget(scroll_area)
            layout.addLayout(time_layout)
            layout.addLayout(concurrent_layout)
            layout.addWidget(confirm_btn)
            
            self.setGeometry(300, 300, 600, 800)
            self.update_window_ids()
            
            # 添加已保存的关键词
            for keyword in self.keywords_list:
                self.keywords_list_widget.addItem(keyword)
                
        def on_mode_change(self):
            """处理模式切换"""
            if self.keywords_radio.isChecked():
                self.current_mode = 'keywords'
                self.keywords_label.show()
                self.keyword_input.show()
                self.keywords_widget.show()
                self.asin_widget.hide()
                # 显示养号模式相关组件
                self.window_list_widget.show()
                self.select_all_btn.show()
                self.group_combo.show()
                self.time_input.show()
                self.group_label.show()
            else:
                self.current_mode = 'asin'
                self.keywords_label.hide()
                self.group_label.hide()
                self.keyword_input.hide()
                # 隐藏所有养号模式相关组件
                self.keywords_widget.hide()
                self.window_list_widget.hide()
                self.select_all_btn.hide()
                self.group_combo.hide()
                self.time_input.hide()
                # 只显示文件选择相关组件
                self.asin_widget.show()
                
        def update_asin(self):
            """更新ASIN列表"""
            self.asin_list.clear()
            self.asin_list_widget.clear()
            input_text = self.asin_input.text().strip()
            if input_text:
                new_asins = [a.strip() for a in input_text.split(',') if a.strip()]
                self.asin_list.extend(new_asins)
                for asin in new_asins:
                    self.asin_list_widget.addItem(asin)
            
        # 保持其他方法不变...
        def toggle_select_all(self):
            any_unchecked = any(not cb.isChecked() for cb in self.all_checkboxes)
            for checkbox in self.all_checkboxes:
                checkbox.setChecked(any_unchecked)
            self.select_all_btn.setText("取消全选" if any_unchecked else "全选")
            
        def update_keywords(self):
            self.keywords_list.clear()
            self.keywords_list_widget.clear()
            input_text = self.keyword_input.text().strip()
            if input_text:
                new_keywords = [k.strip() for k in input_text.split(',') if k.strip()]
                self.keywords_list.extend(new_keywords)
                for keyword in new_keywords:
                    self.keywords_list_widget.addItem(keyword)
            self.save_current_config()
            
        def update_window_ids(self, group_id=None):
            while self.window_list_layout.count():
                child = self.window_list_layout.takeAt(0)
                if child.widget():
                    child.widget().deleteLater()
            
            self.all_checkboxes.clear()
            id_list = get_window_ids(group_id)
            
            for window_id, name in id_list:
                checkbox = QCheckBox(f"ID: {window_id} - {name}")
                checkbox.setChecked(window_id in self.window_ids)
                checkbox.stateChanged.connect(
                    lambda state, wid=window_id: self.on_checkbox_click(wid, state)
                )
                self.window_list_layout.addWidget(checkbox)
                self.all_checkboxes.append(checkbox)
                
        def on_checkbox_click(self, window_id, state):
            if state == Qt.Checked:
                if window_id not in self.window_ids:
                    self.window_ids.append(window_id)
            else:
                if window_id in self.window_ids:
                    self.window_ids.remove(window_id)
            self.save_current_config()
            
            all_checked = all(cb.isChecked() for cb in self.all_checkboxes)
            self.select_all_btn.setText("取消全选" if all_checked else "全选")
            
        def on_group_change(self, group_name):
            group_id = None
            if group_name != "全部":
                groups = get_groups()
                group_id = next((g["id"] for g in groups if g["name"] == group_name), None)
            self.update_window_ids(group_id)
            
        def save_current_config(self):
            save_config(
                self.keywords_list if self.current_mode == 'keywords' else self.asin_list,
                self.window_ids,
                self.time_input.text(),
                self.concurrent_input.text()
            )
            
        def confirm(self):
            self.save_current_config()
            self.close()
            
    app = QApplication.instance() or QApplication(sys.argv)
    window = ConfigWindow()
    window.show()
    app.exec_()
    
    return (window.keywords_list if window.current_mode == 'keywords' else window.file_path_label.text(), 
            window.window_ids,
            int(window.time_input.text()), 
            int(window.concurrent_input.text()),
            window.current_mode)  # 返回当前模式
def read_excel_config(excel_path):
    """
    读取Excel配置文件
    :param excel_path: Excel文件路径
    :return: 配置列表，每项包含[窗口id, 关键字, ASIN, 加购时间, 是否关闭窗口]
    """
    try:
        # 加载工作簿
        wb = load_workbook(excel_path)
        # 获取第一个工作表
        ws = wb.active
        
        # 存储配置信息的列表
        config_list = []
        
        # 从第2行开始读取数据(跳过表头)
        for row in ws.iter_rows(min_row=2):
            # 检查行是否有数据
            if row[1].value:  # B列(索引1)有值才处理
                window_id = str(row[1].value)  # B列 - 窗口ID
                keyword = str(row[4].value) if row[4].value else ""  # E列 - 关键字
                asin = str(row[5].value) if row[5].value else ""  # F列 - ASIN
                cart_time = str(row[6].value) if row[6].value else ""  # G列 - 加购时间
                close_window = bool(row[7].value) if row[7].value else False  # H列 - 是否关闭窗口
                
                config_list.append({
                    'window_id': window_id,
                    'keyword': keyword,
                    'asin': asin,
                    'cart_time': cart_time,
                    'close_window': close_window
                })
        
        return config_list
        
    except Exception as e:
        logging.error(f"读取Excel配置文件失败: {str(e)}")
        raise
def safari(page):

    page_height = page.evaluate('document.documentElement.scrollHeight')
    # 获取所有商品图片
    items = page.query_selector_all("#altImages .item")
    # 如果图片数量大于3个,随机选择3个
    if len(items) > 3:
        items = random.sample(items, 3)
    # 遍历每个商品图片并悬停3秒
    for item in items:
        try:
            # 确保元素仍然附加在DOM上
            page.wait_for_selector("#altImages .item")
            # 使用JavaScript执行hover效果
            page.evaluate("""(element) => {
                const event = new MouseEvent('mouseover', {
                    'view': window,
                    'bubbles': true,
                    'cancelable': true
                });
                element.dispatchEvent(event);
            }""", item)
            time.sleep(3)
        except Exception as e:
            logging.warning(f"hover操作失败: {str(e)}")
            continue

    step = 300  # 每次滚动的像素
    
    # 向下滚动

    # 执行JavaScript代码来滚动到下一页按钮
    page.evaluate("""
        var elements = document.querySelectorAll('.a-button.a-button-image.a-carousel-button.a-carousel-goto-nextpage');
        if (elements.length > 0) {
            var element = elements[0];
            var elementRect = element.getBoundingClientRect();
            var elementTop = elementRect.top;
            var elementHeight = elementRect.height;

            var scrollDistance = elementTop - (window.innerHeight - elementHeight) / 2;
            var step = 20;

            function scrollToElement() {
                if (Math.abs(scrollDistance) > step) {
                    var scrollStep = scrollDistance > 0 ? step : -step;
                    window.scrollBy(0, scrollStep);
                    scrollDistance -= scrollStep;
                    setTimeout(scrollToElement, 10);
                } else {
                    window.scrollBy(0, scrollDistance);
                }
            }

            scrollToElement();
        }
    """)
    # time.sleep(3)
    # # 获取轮播图中的所有图片元素
    # carousel_items = page.query_selector_all("#anonCarousel1 > ol > li")
    # if carousel_items:
    #     # 随机选择一个图片元素
    #     random_item = random.choice(carousel_items)
    #     # 找到图片元素并点击
    #     img = random_item.query_selector("img")
    #     if img:
    #         img.click()
    # time.sleep(8)
    # page.go_back()
    # #等待滚动完成
    time.sleep(2)
    # 获取当前页面滚动位置
    current_position = page.evaluate('window.pageYOffset || document.documentElement.scrollTop')
    # 点击下一页按钮
    for i in range(2):
        try:
            next_button = page.query_selector('.a-button.a-button-image.a-carousel-button.a-carousel-goto-nextpage')
            if next_button:
                next_button.click()
                logging.info("点击了下一页按钮")
                time.sleep(3)
            else:
                logging.warning("未找到下一页按钮")
        except Exception as e:
            logging.error(f"点击下一页按钮失败: {str(e)}")
            continue

    while current_position < page_height - 1600:
        current_position += step
        page.evaluate(f'window.scrollTo(0, {current_position})')
        time.sleep(0.5)  # 滚动间隔时间
    elements = page.query_selector_all('[data-hook="vote-helpful-button"]')
    # 确保elements不为空且index不会越界
    if elements and len(elements) > 0:
        index = random.randint(0, len(elements) - 1)
        page.evaluate("""(element) => {
                element.scrollIntoView({
                    behavior: 'smooth',
                    block: 'center',
                    inline: 'center'
                });
            }""", elements[index])
    
        page.evaluate("""(index) => {
            var elements = document.querySelectorAll('[data-hook="vote-helpful-button"]');
            var length = elements.length;
            if(length > 0) {
                elements[index].click();
            }
        }""", index)
    
    # 等待一下
    time.sleep(5)
    # 向上滚动回来
    while current_position > 0:
        current_position -= step
        page.evaluate(f'window.scrollTo(0, {current_position})')
        time.sleep(0.5)  # 滚动间隔时间
    time.sleep(2)

def main(keywords_list, window_id, run_time, mode,asin,cart_time):
    # logging.info(f"开始处理浏览器 {browser_id}")
    with sync_playwright() as p:
        url = "http://local.adspower.net:50325"
        params = {
            "user_id": window_id
        }

        try:
            if mode == "asin":
                current_time = datetime.datetime.now()
                # 将时间字符串(14:15格式)转换为datetime对象
                target_time = datetime.datetime.strptime(cart_time, "%H:%M:%S")
                # 设置目标时间为今天的对应时间点
                target_time = target_time.replace(year=current_time.year, month=current_time.month, day=current_time.day)

                if current_time.time() > target_time.time():
                    # 如果当前时间已经超过目标时间,将目标时间设置为明天
                    target_time += datetime.timedelta(days=1)

                # 计算需要等待的时间
                wait_seconds = (target_time - current_time).total_seconds()
                if wait_seconds > 0:
                    logging.info(f"等待到指定时间 {cart_time} 再执行加购,还需等待 {wait_seconds} 秒")
                    time.sleep(wait_seconds)
            response = requests.get(f"{url}/api/v1/browser/start", params=params)
            if response.status_code == 200:
                logging.info("浏览器打开请求成功")
                logging.debug(f"响应内容: {response.json()}")
            else:
                logging.error(f"浏览器打开请求失败, 状态码: {response.status_code}")
                logging.error(f"错误响应: {response.text}")
                return
            
            response_data = response.json()
            cdp = response_data["data"]["ws"]["puppeteer"]
            browser = p.chromium.connect_over_cdp(cdp)
            context = browser.contexts[0]
            page = context.new_page()
            # response = requests.post(f"{url}/windowbounds/flexable")
            # logging.debug(f"响应内容: {response.json()}")
            # 不等待页面完全加载就继续执行
            page.goto("https://www.amazon.com/", wait_until="domcontentloaded")
            # 定位搜索框并输入111
            # 定义要搜索的关键词数组
            # 创建简单的UI界面用于输入搜索关键词
            page.wait_for_selector('#twotabsearchtextbox')
            # 设置执行时间限制为1小时
            if mode == 'keywords':
                end_time = time.time() + run_time*60  # 3600秒 = 1小时
                while time.time() < end_time:
                # 遍历关键词数组进行搜索
                    # 随机打乱关键词列表顺序
                    random_keywords = random.sample(keywords_list, len(keywords_list))
                    for keyword in random_keywords:
                        try:
                            if time.time() > end_time:
                                break
                            search_box = page.query_selector('#twotabsearchtextbox')
                            if search_box:
                                # 清空搜索框并输入新关键词
                                search_box.fill('')
                                # 模拟人工输入,每个字符间添加随机延迟
                                for char in keyword:
                                    search_box.type(char)
                                    time.sleep(random.uniform(0.1, 0.3))
                                logging.info(f"正在搜索关键词: {keyword}")
                            else:
                                logging.warning("未找到搜索框元素")
                                continue
                            
                            # 点击搜索按钮
                            page.click("#nav-search-submit-button")
                            
                            # 等待搜索结果加载
                            time.sleep(2)

                            # 等待搜索结果加载
                            page.wait_for_selector('[data-component-type="s-search-result"]')
                            
                            # 获取所有搜索结果元素
                            search_results = page.query_selector_all('[data-component-type="s-search-result"]')
                            
                            # 如果结果少于10个，使用实际数量
                            max_results = len(search_results)
                            
                            if max_results > 0:
                                # 将搜索结果分成三部分
                                first_section = list(range(min(10, max_results)))  # 前10个
                                middle_section = list(range(10, min(20, max_results)))  # 中间10个
                                last_section = list(range(20, max_results))  # 后面的所有
                                
                                # 从每部分随机选择3个
                                random_first = random.sample(first_section, min(3, len(first_section)))
                                random_middle = random.sample(middle_section, min(3, len(middle_section))) if middle_section else []
                                random_last = random.sample(last_section, min(3, len(last_section))) if last_section else []
                                
                                # 合并三个部分的选择结果
                                random_indices = random_first + random_middle + random_last
                                
                                for random_index in random_indices:
                                    try:
                                        if time.time() > end_time:
                                            break
                                            page.wait_for_selector('[data-component-type="s-search-result"]')
                                        search_results = page.query_selector_all('[data-component-type="s-search-result"]')
                                        selected_result = search_results[random_index]
                                        
                                        # 点击选中的结果
                                        image_container = selected_result.query_selector('[data-component-type="s-product-image"]')
                                        if image_container:
                                            # 滚动到图片容器位置
                                            page.evaluate("""(element) => {
                                                element.scrollIntoView({
                                                    behavior: 'smooth',
                                                    block: 'center',
                                                    inline: 'center'
                                                });
                                            }""", image_container)
                                            time.sleep(1)  # 等待滚动完成
                                            image_container.click()
                                        else:
                                            logging.warning("未找到商品图片容器")
                                            selected_result.click()  # 如果找不到图片容器，则点击整个结果项
                                        logging.info(f"点击了第 {random_index + 1} 个搜索结果")
                                        # 获取页面高度
                                        time.sleep(5)
                                        safari(page)
                                        # 如果JavaScript返回失败,尝试重新加载搜索页面
                                        page.goto(f"https://www.amazon.com/s?k={keyword}",wait_until="domcontentloaded")
                                        page.wait_for_load_state('load', timeout=10000)
                                    except Exception as e:
                                        logging.error(f"处理搜索结果时出错: {str(e)}")
                                        page.goto(f"https://www.amazon.com/s?k={keyword}",wait_until="domcontentloaded")
                                        continue
                        except Exception as e:
                            page.goto("https://www.amazon.com/", wait_until="domcontentloaded")
                            logging.error(f"处理关键词 {keyword} 时出错: {str(e)}")
                            continue
            else:
                search_term = keywords_list
                asin = asin
               
                # 先搜索关键词
                search_box = page.query_selector('#twotabsearchtextbox')
                if search_box:
                    search_box.fill('')
                    for char in search_term:
                        search_box.type(char)
                        time.sleep(random.uniform(0.1, 0.3))
                    logging.info(f"正在搜索关键词: {search_term}")
                    
                    # 点击搜索按钮
                    page.click("#nav-search-submit-button")
                    time.sleep(2)
                    
                    # 等待搜索结果加载
                    logging.info("等待搜索结果加载")
                    page.wait_for_selector('[data-component-type="s-search-result"]')
                    
                    # 查找指定ASIN的商品
                    logging.info("获取所有搜索结果")
                    search_results = page.query_selector_all('[data-component-type="s-search-result"]')
                    target_found = False
                    logging.info(f"找到 {len(search_results)} 个搜索结果")
                    choices = random.sample(range(len(search_results)), 2)
                    logging.info(f"随机选择索引: {choices}")
                    
                    # 在点击随机商品后再查找目标ASIN
                    for index, result in enumerate(search_results):
                        try:
                            logging.info(f"处理第 {index+1} 个商品")
                            new_search_results = page.query_selector_all('[data-component-type="s-search-result"]')
                            new_result = new_search_results[index]
                            result_asin = new_search_results[index].get_attribute('data-asin')
                            logging.info(f"商品ASIN: {result_asin}")
                            
                            if result_asin == asin or index in choices:
                                logging.info(f"找到目标商品或随机选中商品")
                                try:
                                    image_container = new_result.query_selector('[data-component-type="s-product-image"]')
                                    if image_container:
                                        try:
                                            logging.info("滚动到商品位置")
                                            page.evaluate("""(element) => {
                                                element.scrollIntoView({
                                                    behavior: 'smooth',
                                                    block: 'center',
                                                    inline: 'center'
                                                });
                                            }""", image_container)
                                            time.sleep(1)
                                            
                                            logging.info("点击商品图片")
                                            image_container.click()
                                            time.sleep(5)
                                            
                                            logging.info("开始浏览商品详情")
                                            safari(page)
                                            time.sleep(2)
                                            
                                            logging.info("点击加入购物车按钮")
                                            page.click("#add-to-cart-button")
                                            try:
                                                page.click('#attachSiNoCoverage > span > input', timeout=5000)
                                            except:
                                                pass
                                            time.sleep(5)
                                            
                                            logging.info(f"返回搜索页面: {search_term}")
                                            page.goto(f"https://www.amazon.com/s?k={search_term}",wait_until="domcontentloaded")
                                            target_found = True
                                            
                                        except Exception as e:
                                            logging.error(f"处理商品详情时出错: {str(e)}")
                                            # 返回搜索页面继续处理下一个商品
                                            page.goto(f"https://www.amazon.com/s?k={search_term}",wait_until="domcontentloaded")
                                            continue
                                except Exception as e:
                                    logging.error(f"获取商品图片容器时出错: {str(e)}")
                                    continue
                        except Exception as e:
                            logging.error(f"处理搜索结果项时出错: {str(e)}")
                            continue

                            
                            
                        else:
                            logging.warning("未找到搜索框元素")
                            continue
                       
                
                        time.sleep(3)
                    logging.info("点击购物车按钮")
                    page.click("#nav-cart-count-container")
                    time.sleep(5)
                    
                    logging.info("定位Active Items区域")
                    active_items = page.query_selector('[data-name="Active Items"]')
                    goods = active_items.query_selector_all("[data-csa-c-owner='CartX']") if active_items else []
                    logging.info(f"找到 {len(goods)} 个商品")
                    
                    try:
                        if len(goods) >= 2:
                            selected_indices = random.sample(range(len(goods)), 2)
                            logging.info(f"随机选择商品索引: {selected_indices}")
                            
                            for idx in selected_indices:
                                logging.info(f"处理第 {idx+1} 个商品")
                                goods[idx].scroll_into_view_if_needed()
                                time.sleep(random.uniform(1, 2))
                                
                                logging.info("准备打开新窗口")
                                with page.expect_popup() as popup_info:
                                    goods[idx].query_selector(".a-truncate-cut").click()
                                    logging.info("点击商品链接")
                                    
                                new_page = popup_info.value
                                new_page.bring_to_front()
                                logging.info("新窗口已打开并切换")
                                time.sleep(5)
                                
                                logging.info("开始浏览商品详情")
                                safari(new_page)
                                
                                logging.info("返回购物车页面")
                                page.bring_to_front()
                                time.sleep(random.uniform(2, 3))
                                
                                logging.info("重新获取商品列表")
                                goods = page.query_selector_all("[data-csa-c-owner='CartX']")
                        else:
                            logging.warning("商品数量不足2个,跳过点击")

                    except Exception as e:
                        logging.error(f"点击商品时发生错误: {str(e)}")
                        raise
        except Exception as e:
            logging.error(f"点击商品时发生错误: {str(e)}")
            raise
                    
            

           
                    
def run_browser(window_id, keywords_list, run_time,mode,should_close,asin,cart_time):
    try:
        logging.info(f"开始执行浏览器 {window_id} 的任务")
        main(keywords_list,window_id,run_time,mode,asin,cart_time)
        logging.info(f"浏览器 {window_id} 任务执行完成")
        if should_close:
            closeWindow(window_id)
        logging.info(f"浏览器 {window_id} 已关闭")
    except Exception as e:
        logging.error(f"浏览器 {window_id} 执行出错: {str(e)}\n{traceback.format_exc()}")
        raise e

if __name__ == "__main__":
    try:
        config = configparser.ConfigParser()
        current_working_directory = os.getcwd()
        logging.info(f"当前工作目录: {current_working_directory}")
        search_keywords,window_ids,run_time,open_count,mode = get_search_keywords()
        if mode == "asin" :
            config_list = read_excel_config(search_keywords)
# 从config_list中提取window_ids
            window_ids, close_windows, asins, cart_times, keywords = zip(*[(config['window_id'], config['close_window'], config['asin'], config['cart_time'], config['keyword']) for config in config_list])
        #all_browser_ids = getAllWindow(start_num,end_num)
        logging.info(f"总共需要处理 {len(window_ids)} 个浏览器实例")
        
        with ThreadPoolExecutor(max_workers=open_count) as executor:
            futures = []
            # 为每个浏览器添加随机延迟启动
            for browser_args in window_ids:
               
                # 添加1-5秒的随机延迟
                delay = random.uniform(1, 5)
                time.sleep(delay)
                logging.info(f"浏览器 {browser_args} 延迟 {delay:.2f} 秒后启动")
                if mode == 'asin':
                    should_close = close_windows[window_ids.index(browser_args)]
                    asin = asins[window_ids.index(browser_args)]
                    search_keyword = keywords[window_ids.index(browser_args)]
                    cart_time = cart_times[window_ids.index(browser_args)]
                else:
                    should_close = True
                    asin = ''
                    cart_time = ''
                    search_keyword = search_keywords
                    
                future = executor.submit(run_browser, browser_args, search_keyword, run_time, mode, should_close,asin,cart_time)
                futures.append(future)
                
            logging.info("所有任务已提交到线程池，每个浏览器都有随机延迟启动")
            
                
        logging.info("主程序执行完成")
    except Exception as e:
        logging.error(f"主程序执行出错: {str(e)}\n{traceback.format_exc()}")
        raise
