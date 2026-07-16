import sys
import os
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QLabel, QFileDialog, QTextEdit, QLineEdit, QComboBox)
from PySide6.QtGui import QFont, QPalette, QColor
from PySide6.QtCore import Qt

class NewsCrawlerWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("RSS智能新闻爬虫与导出系统")
        self.resize(650, 500)
        
        self.setStyleSheet("""
            QMainWindow {
                background-color: #1a1a24;
            }
            QLabel {
                color: #e2e2eb;
                font-size: 13px;
                font-family: 'Segoe UI', Microsoft YaHei, Arial;
            }
            QPushButton {
                background-color: #00bcd4;
                color: #1a1a24;
                border-radius: 4px;
                padding: 10px 20px;
                font-weight: bold;
                font-size: 13px;
            }
            QPushButton:hover {
                background-color: #26c6da;
                color: #ffffff;
            }
            QComboBox {
                background-color: #2b2b36;
                color: #ffffff;
                border: 1px solid #4f4f5f;
                border-radius: 4px;
                padding: 6px;
                font-size: 13px;
            }
            QLineEdit {
                background-color: #2b2b36;
                color: #ffffff;
                border: 1px solid #4f4f5f;
                border-radius: 4px;
                padding: 6px;
                font-size: 13px;
            }
            QTextEdit {
                background-color: #2b2b36;
                color: #80deea;
                border: 1px solid #4f4f5f;
                border-radius: 4px;
                font-family: Consolas, Monaco, monospace;
                font-size: 12px;
            }
        """)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        
        layout.addWidget(QLabel("<h2>📰 RSS 智能新闻爬虫与导出系统</h2>"))
        
        # 1. 订阅源选择
        layout.addWidget(QLabel("选择订阅源 (Preset RSS Feed):"))
        self.combo_feed = QComboBox()
        self.combo_feed.addItem("BBC News (全球新闻)", "http://feeds.bbci.co.uk/news/rss.xml")
        self.combo_feed.addItem("TechCrunch (科技快讯)", "https://techcrunch.com/feed/")
        self.combo_feed.addItem("纽约时报 (The New York Times)", "https://rss.nytimes.com/services/xml/rss/nyt/HomePage.xml")
        self.combo_feed.addItem("自定义订阅源 (Custom RSS URL)...", "custom")
        self.combo_feed.currentIndexChanged.connect(self.on_feed_changed)
        layout.addWidget(self.combo_feed)

        # 自定义订阅源输入框
        self.lbl_custom_url = QLabel("输入自定义 RSS Feed URL:")
        self.txt_custom_url = QLineEdit()
        self.txt_custom_url.setPlaceholderText("https://example.com/rss.xml")
        layout.addWidget(self.lbl_custom_url)
        layout.addWidget(self.txt_custom_url)
        
        # 隐藏自定义输入框，只有选择自定义时显示
        self.lbl_custom_url.hide()
        self.txt_custom_url.hide()

        # 2. 导出路径选择
        layout.addWidget(QLabel("选择导出文件夹 (Target Export Directory):"))
        self.lbl_folder = QLabel("未选择导出文件夹")
        layout.addWidget(self.lbl_folder)
        
        btn_select = QPushButton("选择导出路径")
        btn_select.clicked.connect(self.select_folder)
        layout.addWidget(btn_select)

        # 3. 输出文件名
        layout.addWidget(QLabel("设置输出 Excel 文件名:"))
        self.txt_output = QLineEdit("daily_news_export.xlsx")
        layout.addWidget(self.txt_output)
        
        # 4. 开始按钮
        btn_run = QPushButton("⚡ 开始爬取新闻并导出")
        btn_run.setStyleSheet("""
            QPushButton {
                background-color: #4caf50;
                color: white;
                font-size: 14px;
            }
            QPushButton:hover {
                background-color: #66bb6a;
            }
        """)
        btn_run.clicked.connect(self.run_process)
        layout.addWidget(btn_run)
        
        # 5. 日志与终端预览区
        layout.addWidget(QLabel("运行日志与控制台输出:"))
        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        layout.addWidget(self.log_area)
        
        self.selected_dir = ""

    def on_feed_changed(self, index):
        data = self.combo_feed.currentData()
        if data == "custom":
            self.lbl_custom_url.show()
            self.txt_custom_url.show()
        else:
            self.lbl_custom_url.hide()
            self.txt_custom_url.hide()

    def select_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "选择保存 Excel 的目标文件夹")
        if folder:
            self.selected_dir = folder
            self.lbl_folder.setText(f"文件夹: {folder}")
            self.log_area.append(f"[系统] 已选择保存路径: {folder}")

    def run_process(self):
        # 校验保存路径
        if not self.selected_dir:
            self.log_area.append("错误: 请先选择保存路径文件夹！")
            return
            
        # 确定订阅源 URL
        feed_data = self.combo_feed.currentData()
        if feed_data == "custom":
            feed_url = self.txt_custom_url.text().strip()
            if not feed_url:
                self.log_area.append("错误: 自定义 RSS URL 不能为空！")
                return
        else:
            feed_url = feed_data
            
        # 拼接输出文件名
        output_name = self.txt_output.text().strip()
        if not output_name.endswith(('.xlsx', '.xls')):
            output_name += ".xlsx"
        output_path = os.path.join(self.selected_dir, output_name)
        
        self.log_area.append(f"\n[任务] 开始爬取: {feed_url}...")
        self.log_area.append(f"[任务] 目标保存文件: {output_path}")
        
        try:
            # 引入爬虫工具库
            sys.path.append(r"D:\Programs\agent-office-forge")
            import agent_office_forge
            
            result = agent_office_forge.web_scrape_rss_feed(feed_url, output_path)
            self.log_area.append(f"[结果] {result}")
            
            # 如果成功，用 pandas 读取并预览前 3 条新闻到日志中
            if os.path.exists(output_path):
                import pandas as pd
                df = pd.read_excel(output_path)
                self.log_area.append(f"[数据] 预览成功抓取的前 3 条记录：")
                for i, row in df.head(3).iterrows():
                    self.log_area.append(f"  - 标题: {row.get('Title', 'N/A')}")
                    self.log_area.append(f"    日期: {row.get('Published_Date', 'N/A')}")
                    self.log_area.append(f"    链接: {row.get('Link', 'N/A')}\n")
        except Exception as e:
            self.log_area.append(f"[出错] 运行失败: {e}")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = NewsCrawlerWindow()
    window.show()
    sys.exit(app.exec())
