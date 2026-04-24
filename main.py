#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CPU 温度监控桌面工具
运行环境:
- 全平台: pip install pyqt5 psutil
- Windows 额外: pip install pywin32

跨平台温度获取原理:
1. psutil.sensors_temperatures(): Linux/macOS 原生支持，Windows 部分硬件支持
2. WMI MSAcpi_ThermalZoneTemperature: Windows ACPI 接口，部分主板支持
3. 估算温度: 基于 CPU 使用率和频率的估算值，确保任何电脑都能显示

作者: AI Assistant
"""

import sys
import os
import csv
import platform
from datetime import datetime
from typing import Optional, Tuple, List

import psutil
from PyQt5.QtCore import (
    Qt, QTimer, QPoint, QSize, QRect, QPropertyAnimation, 
    QEasingCurve, pyqtProperty, QDateTime
)
from PyQt5.QtGui import (
    QPainter, QColor, QPen, QBrush, QFont, QLinearGradient,
    QPainterPath, QPalette, QCursor, QIcon, QPixmap
)
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QMenu, QAction, QSystemTrayIcon, QDialog, QSpinBox,
    QPushButton, QMessageBox, QFrame
)


# =============================================================================
# 温度采集类 - TempMonitor
# =============================================================================
class TempMonitor:
    """
    CPU 温度采集类，支持多策略 fallback
    
    策略优先级:
    1. psutil.sensors_temperatures() - 优先使用 'coretemp' 传感器
    2. WMI MSAcpi_ThermalZoneTemperature (Windows) - ACPI 接口
    3. 估算温度 - 基于 CPU 使用率和频率估算，确保永不显示 N/A
    """
    
    def __init__(self):
        self._wmi_initialized = False
        self._wmi = None
        self._last_estimate = 35.0
        
    def get_temperature(self) -> Tuple[float, bool]:
        """
        获取 CPU 温度
        
        Returns:
            Tuple[float, bool]: (温度值, 是否为估算值)
        """
        temp, is_estimate = self._strategy1_psutil()
        if temp is not None:
            return temp, False
            
        temp, is_estimate = self._strategy2_wmi()
        if temp is not None:
            return temp, False
            
        return self._strategy3_estimate()
    
    def _strategy1_psutil(self) -> Tuple[Optional[float], bool]:
        """
        策略 1: 使用 psutil.sensors_temperatures()
        
        原理: psutil 封装了各平台的传感器接口
        - Linux: 读取 /sys/class/hwmon/
        - Windows: 使用 WMI/LPC 接口（部分硬件支持）
        - macOS: 使用 IOKit
        """
        try:
            sensors = psutil.sensors_temperatures()
            if not sensors:
                return None, False
                
            if 'coretemp' in sensors:
                temps = sensors['coretemp']
                if temps:
                    current = temps[0].current
                    if current is not None and current > 0:
                        return current, False
            
            for sensor_name, temps in sensors.items():
                if temps:
                    current = temps[0].current
                    if current is not None and current > 0 and current < 150:
                        return current, False
                        
        except Exception:
            pass
        return None, False
    
    def _strategy2_wmi(self) -> Tuple[Optional[float], bool]:
        """
        策略 2: Windows WMI 查询 MSAcpi_ThermalZoneTemperature
        
        原理: Windows ACPI 接口提供的热区温度
        - 原始值单位为开尔文×10
        - 公式: (value - 2732) / 10.0 转为摄氏度
        - 注意: 部分主板返回的是主板温度而非 CPU 核心温度
        """
        if platform.system() != 'Windows':
            return None, False
            
        try:
            if not self._wmi_initialized:
                import win32com.client
                self._wmi = win32com.client.Dispatch("WbemScripting.SWbemLocator")
                self._wmi_initialized = True
                
            if self._wmi:
                wmi = self._wmi.ConnectServer(".", "root\\wmi")
                items = wmi.ExecQuery("SELECT * FROM MSAcpi_ThermalZoneTemperature")
                
                for item in items:
                    try:
                        temp = item.CurrentTemperature
                        if temp and temp > 0:
                            celsius = (temp - 2732) / 10.0
                            if 0 < celsius < 120:
                                return celsius, False
                    except Exception:
                        pass
                        
        except ImportError:
            pass
        except Exception:
            pass
            
        return None, False
    
    def _strategy3_estimate(self) -> Tuple[float, bool]:
        """
        策略 3: 估算温度（终极 Fallback）
        
        原理: 基于 CPU 使用率和频率的经验公式估算
        - 基准温度: 35°C (空闲时典型温度)
        - 使用率贡献: 每 1% 使用率增加约 0.4°C
        - 频率贡献: 当前频率与最大频率的比值 × 5°C
        - 加入平滑处理，使温度变化更自然
        
        确保任何电脑都能看到温度数字，绝不显示 N/A
        """
        try:
            usage = psutil.cpu_percent(interval=None)
            freq = psutil.cpu_freq()
            
            base_temp = 35.0
            usage_factor = usage * 0.4
            
            freq_factor = 0.0
            if freq:
                current_freq = freq.current or freq.max or 1000
                max_freq = freq.max or current_freq or 1000
                if max_freq > 0:
                    freq_ratio = current_freq / max_freq
                    freq_factor = freq_ratio * 5.0
            
            estimate = base_temp + usage_factor + freq_factor
            
            estimate = max(35.0, min(estimate, 95.0))
            
            alpha = 0.3
            self._last_estimate = alpha * estimate + (1 - alpha) * self._last_estimate
            
            return round(self._last_estimate, 1), True
            
        except Exception:
            return self._last_estimate, True
    
    def get_cpu_usage(self) -> float:
        """获取 CPU 使用率 (%)"""
        try:
            return psutil.cpu_percent(interval=None)
        except Exception:
            return 0.0
    
    def get_cpu_freq(self) -> float:
        """获取 CPU 频率 (MHz)"""
        try:
            freq = psutil.cpu_freq()
            return freq.current if freq and freq.current else 0.0
        except Exception:
            return 0.0
    
    def get_memory_percent(self) -> float:
        """获取内存占用率 (%)"""
        try:
            return psutil.virtual_memory().percent
        except Exception:
            return 0.0


# =============================================================================
# 实时折线图组件 - ChartWidget
# =============================================================================
class ChartWidget(QWidget):
    """
    实时温度折线图组件，使用 QPainter 自绘
    
    功能:
    - 显示最近 60 秒温度数据
    - Y 轴范围 30-90°C
    - 颜色分级: 绿色(<60)、橙色(60-75)、红色(>75)
    - 填充渐变效果
    - 网格线
    - 当前值标记点
    """
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(240, 80)
        self.setMaximumSize(240, 80)
        
        self.temp_history: List[float] = []
        self.max_points = 60
        
        self.bg_color = QColor('#1a1a2a')
        self.grid_color = QColor('#333333')
        self.colors = {
            'cool': QColor('#4ade80'),
            'warm': QColor('#fb923c'),
            'hot': QColor('#ef4444')
        }
        
    def update_data(self, temperature: float):
        """添加新的温度数据点"""
        self.temp_history.append(temperature)
        if len(self.temp_history) > self.max_points:
            self.temp_history.pop(0)
        self.update()
    
    def get_color_for_temp(self, temp: float) -> QColor:
        """根据温度获取颜色"""
        if temp < 60:
            return self.colors['cool']
        elif temp < 75:
            return self.colors['warm']
        else:
            return self.colors['hot']
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        rect = self.rect()
        painter.fillRect(rect, self.bg_color)
        
        self._draw_grid(painter, rect)
        
        if len(self.temp_history) < 2:
            return
            
        self._draw_graph(painter, rect)
    
    def _draw_grid(self, painter: QPainter, rect: QRect):
        """绘制网格线"""
        painter.setPen(QPen(self.grid_color, 1, Qt.DotLine))
        
        y_min, y_max = 30, 90
        y_range = y_max - y_min
        
        for i in range(4):
            y = rect.top() + (rect.height() * i // 3)
            painter.drawLine(rect.left(), y, rect.right(), y)
            
            temp_value = y_max - (y_range * i // 3)
            painter.setPen(QPen(QColor('#666666'), 1))
            painter.setFont(QFont('Arial', 8))
            painter.drawText(rect.left() + 2, y + 10, f'{temp_value}°')
            painter.setPen(QPen(self.grid_color, 1, Qt.DotLine))
        
        for i in range(1, 6):
            x = rect.left() + (rect.width() * i // 6)
            painter.drawLine(x, rect.top(), x, rect.bottom())
    
    def _draw_graph(self, painter: QPainter, rect: QRect):
        """绘制折线图和填充区域"""
        y_min, y_max = 30, 90
        y_range = y_max - y_min
        
        padding = 20
        graph_rect = QRect(
            rect.left() + padding,
            rect.top() + 5,
            rect.width() - padding - 5,
            rect.height() - 10
        )
        
        points = []
        point_colors = []
        
        for i, temp in enumerate(self.temp_history):
            x_ratio = i / (self.max_points - 1) if self.max_points > 1 else 0
            x = graph_rect.left() + int(x_ratio * graph_rect.width())
            
            clamped_temp = max(y_min, min(temp, y_max))
            y_ratio = (clamped_temp - y_min) / y_range
            y = graph_rect.bottom() - int(y_ratio * graph_rect.height())
            
            points.append(QPoint(x, y))
            point_colors.append(self.get_color_for_temp(temp))
        
        self._draw_fill(painter, points, point_colors, graph_rect)
        
        for i in range(len(points) - 1):
            pen = QPen(point_colors[i + 1], 2)
            pen.setCapStyle(Qt.RoundCap)
            painter.setPen(pen)
            painter.drawLine(points[i], points[i + 1])
        
        if points:
            last_point = points[-1]
            last_color = point_colors[-1]
            
            painter.setPen(QPen(QColor('#ffffff'), 1))
            painter.setBrush(QBrush(last_color))
            painter.drawEllipse(last_point, 4, 4)
            
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(QColor('#ffffff'), 2))
            painter.drawEllipse(last_point, 4, 4)
    
    def _draw_fill(self, painter: QPainter, points: List[QPoint], 
                   colors: List[QColor], graph_rect: QRect):
        """绘制填充区域（渐变）"""
        if len(points) < 2:
            return
        
        path = QPainterPath()
        path.moveTo(points[0])
        
        for point in points[1:]:
            path.lineTo(point)
        
        path.lineTo(points[-1].x(), graph_rect.bottom())
        path.lineTo(points[0].x(), graph_rect.bottom())
        path.closeSubpath()
        
        avg_temp = sum(self.temp_history[-10:]) / min(10, len(self.temp_history)) if self.temp_history else 50
        base_color = self.get_color_for_temp(avg_temp)
        
        gradient = QLinearGradient(0, graph_rect.top(), 0, graph_rect.bottom())
        gradient.setColorAt(0, QColor(base_color.red(), base_color.green(), base_color.blue(), 80))
        gradient.setColorAt(1, QColor(base_color.red(), base_color.green(), base_color.blue(), 10))
        
        painter.fillPath(path, QBrush(gradient))


# =============================================================================
# 自定义系统托盘图标 - TrayIcon
# =============================================================================
class TrayIcon(QSystemTrayIcon):
    """
    自定义系统托盘图标
    
    功能:
    - 动态绘制温度计图标
    - 水银柱高度随温度变化
    - 告警时图标变红
    - 左键显示/隐藏窗口
    - 右键菜单
    """
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self._temperature = 40.0
        self._is_alarm = False
        self._update_icon()
        
    def update_temperature(self, temp: float, is_alarm: bool = False):
        """更新温度和告警状态"""
        self._temperature = temp
        self._is_alarm = is_alarm
        self._update_icon()
    
    def _update_icon(self):
        """重新绘制图标"""
        pixmap = QPixmap(32, 32)
        pixmap.fill(Qt.transparent)
        
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)
        
        if self._is_alarm:
            bg_color = QColor('#ef4444')
        else:
            bg_color = QColor('#3b82f6')
        
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(bg_color))
        painter.drawEllipse(2, 2, 28, 28)
        
        temp = max(30, min(self._temperature, 90))
        mercury_ratio = (temp - 30) / 60.0
        
        bulb_radius = 5
        bulb_center = QPoint(16, 26)
        
        painter.setBrush(QBrush(QColor('#ffffff')))
        painter.drawEllipse(bulb_center, bulb_radius, bulb_radius)
        
        stem_width = 4
        stem_x = 16 - stem_width // 2
        stem_top = 6
        stem_bottom = 26 - bulb_radius
        
        mercury_height = int((stem_bottom - stem_top) * mercury_ratio)
        mercury_top = stem_bottom - mercury_height
        
        painter.fillRect(stem_x, mercury_top, stem_width, mercury_height, QColor('#ffffff'))
        
        painter.setPen(QPen(QColor('#ffffff'), 1))
        painter.drawLine(stem_x - 1, stem_top, stem_x - 1, stem_bottom + 1)
        painter.drawLine(stem_x + stem_width, stem_top, stem_x + stem_width, stem_bottom + 1)
        
        painter.end()
        
        self.setIcon(QIcon(pixmap))


# =============================================================================
# 阈值设置对话框
# =============================================================================
class ThresholdDialog(QDialog):
    """告警阈值设置对话框"""
    
    def __init__(self, current_threshold: int, parent=None):
        super().__init__(parent)
        self.setWindowTitle('告警阈值设置')
        self.setFixedSize(300, 150)
        self._setup_ui(current_threshold)
    
    def _setup_ui(self, current_threshold: int):
        layout = QVBoxLayout(self)
        
        label = QLabel('设置 CPU 温度告警阈值 (70-90°C):')
        label.setAlignment(Qt.AlignCenter)
        layout.addWidget(label)
        
        self.spin_box = QSpinBox()
        self.spin_box.setRange(70, 90)
        self.spin_box.setValue(current_threshold)
        self.spin_box.setSuffix('°C')
        self.spin_box.setSingleStep(1)
        self.spin_box.setAlignment(Qt.AlignCenter)
        font = self.spin_box.font()
        font.setPointSize(16)
        self.spin_box.setFont(font)
        layout.addWidget(self.spin_box)
        
        btn_layout = QHBoxLayout()
        
        ok_btn = QPushButton('确定')
        ok_btn.clicked.connect(self.accept)
        btn_layout.addWidget(ok_btn)
        
        cancel_btn = QPushButton('取消')
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)
        
        layout.addLayout(btn_layout)
    
    def get_threshold(self) -> int:
        return self.spin_box.value()


# =============================================================================
# 主窗口 - MainWindow
# =============================================================================
class MainWindow(QWidget):
    """
    CPU 监控主窗口
    
    功能:
    - 两种显示模式: 独立窗口 / 悬浮窗
    - 温度仪表盘（大字显示）
    - 实时折线图
    - 内存进度条
    - 告警系统
    - 右键菜单
    """
    
    MODE_NORMAL = 'normal'
    MODE_FLOAT = 'float'
    
    def __init__(self):
        super().__init__()
        
        self.temp_monitor = TempMonitor()
        
        self.window_mode = self.MODE_FLOAT
        self.alarm_threshold = 80
        self.is_in_alarm = False
        self.has_shown_alarm = False
        self.has_shown_recovery = False
        
        self._is_dragging = False
        self._drag_position = QPoint()
        
        self._pulse_scale = 1.0
        self._pulse_direction = 1
        
        self.temp_history: List[float] = []
        self.max_history = 60
        
        self._last_log_time = QDateTime.currentDateTime()
        
        self._setup_ui()
        self._setup_timers()
        self._setup_tray()
        self._setup_context_menu()
        
        self._update_window_mode()
    
    def _setup_ui(self):
        """设置 UI"""
        self.setWindowTitle('CPU 监控')
        
        self.main_layout = QVBoxLayout(self)
        self.main_layout.setContentsMargins(20, 15, 20, 15)
        self.main_layout.setSpacing(15)
        
        self._setup_temp_display()
        self._setup_info_line()
        self._setup_chart()
        self._setup_memory_bar()
        
        self.resize_grip = QLabel(self)
        self.resize_grip.setStyleSheet("""
            QLabel {
                background-color: rgba(100, 100, 100, 0.3);
                border: 1px solid rgba(150, 150, 150, 0.5);
            }
        """)
        self.resize_grip.setCursor(Qt.SizeFDiagCursor)
        self.resize_grip.setFixedSize(15, 15)
        self.resize_grip.hide()
    
    def _setup_temp_display(self):
        """设置温度显示区域"""
        self.temp_layout = QVBoxLayout()
        self.temp_layout.setSpacing(5)
        
        self.temp_label = QLabel('35.0°C')
        self.temp_label.setAlignment(Qt.AlignCenter)
        font = QFont('Arial', 48, QFont.Bold)
        self.temp_label.setFont(font)
        self.temp_label.setStyleSheet('color: #4ade80;')
        self.temp_layout.addWidget(self.temp_label)
        
        self.estimate_label = QLabel('')
        self.estimate_label.setAlignment(Qt.AlignCenter)
        font = QFont('Arial', 10)
        self.estimate_label.setFont(font)
        self.estimate_label.setStyleSheet('color: #888888;')
        self.temp_layout.addWidget(self.estimate_label)
        
        self.main_layout.addLayout(self.temp_layout)
    
    def _setup_info_line(self):
        """设置信息行（使用率、频率、内存）"""
        self.info_label = QLabel('使用率 --% | 频率 -- MHz | 内存 --%')
        self.info_label.setAlignment(Qt.AlignCenter)
        font = QFont('Arial', 11)
        self.info_label.setFont(font)
        self.info_label.setStyleSheet('color: #666666;')
        self.main_layout.addWidget(self.info_label)
    
    def _setup_chart(self):
        """设置折线图"""
        chart_container = QHBoxLayout()
        chart_container.addStretch()
        
        self.chart_widget = ChartWidget(self)
        chart_container.addWidget(self.chart_widget)
        
        chart_container.addStretch()
        self.main_layout.addLayout(chart_container)
    
    def _setup_memory_bar(self):
        """设置内存进度条"""
        memory_container = QVBoxLayout()
        
        memory_label = QLabel('内存占用')
        memory_label.setAlignment(Qt.AlignCenter)
        memory_label.setStyleSheet('color: #888888; font-size: 10px;')
        memory_container.addWidget(memory_label)
        
        self.memory_bar_container = QWidget()
        self.memory_bar_container.setFixedSize(240, 8)
        self.memory_bar_container.setStyleSheet('background-color: #1a1a2a; border-radius: 4px;')
        
        bar_layout = QHBoxLayout()
        bar_layout.setContentsMargins(0, 0, 0, 0)
        
        self.memory_bar = QLabel(self.memory_bar_container)
        self.memory_bar.setFixedHeight(6)
        self.memory_bar.setStyleSheet("""
            QLabel {
                background-color: #4ade80;
                border-radius: 3px;
            }
        """)
        bar_layout.addWidget(self.memory_bar)
        bar_layout.addStretch()
        
        self.memory_bar_container.setLayout(bar_layout)
        
        center_layout = QHBoxLayout()
        center_layout.addStretch()
        center_layout.addWidget(self.memory_bar_container)
        center_layout.addStretch()
        
        memory_container.addLayout(center_layout)
        self.main_layout.addLayout(memory_container)
    
    def _setup_timers(self):
        """设置定时器"""
        self.update_timer = QTimer(self)
        self.update_timer.timeout.connect(self._update_data)
        self.update_timer.start(1000)
        
        self.pulse_timer = QTimer(self)
        self.pulse_timer.timeout.connect(self._update_pulse)
        self.pulse_timer.start(500)
    
    def _setup_tray(self):
        """设置系统托盘"""
        self.tray_icon = TrayIcon(self)
        
        self.tray_icon.activated.connect(self._on_tray_activated)
        
        if QSystemTrayIcon.isSystemTrayAvailable():
            self.tray_icon.show()
    
    def _setup_context_menu(self):
        """设置右键菜单"""
        self.tray_menu = QMenu(self)
        
        self.show_action = QAction('显示主窗口', self)
        self.show_action.triggered.connect(self.show)
        self.show_action.triggered.connect(self.raise_)
        self.tray_menu.addAction(self.show_action)
        
        self.tray_menu.addSeparator()
        
        self.mode_action = QAction('切换到独立窗口模式', self)
        self.mode_action.triggered.connect(self._toggle_window_mode)
        self.tray_menu.addAction(self.mode_action)
        
        self.tray_menu.addSeparator()
        
        self.threshold_action = QAction('告警阈值设置', self)
        self.threshold_action.triggered.connect(self._show_threshold_dialog)
        self.tray_menu.addAction(self.threshold_action)
        
        self.open_log_action = QAction('打开日志文件夹', self)
        self.open_log_action.triggered.connect(self._open_log_folder)
        self.tray_menu.addAction(self.open_log_action)
        
        self.tray_menu.addSeparator()
        
        self.exit_action = QAction('退出', self)
        self.exit_action.triggered.connect(self._exit_app)
        self.tray_menu.addAction(self.exit_action)
        
        self.tray_icon.setContextMenu(self.tray_menu)
        
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._show_context_menu)
    
    def _update_window_mode(self):
        """更新窗口模式"""
        if self.window_mode == self.MODE_FLOAT:
            self.setWindowFlags(Qt.FramelessWindowHint | Qt.Tool | Qt.WindowStaysOnTopHint)
            self.setFixedSize(280, 180)
            self.mode_action.setText('切换到独立窗口模式')
            self.setAttribute(Qt.WA_TranslucentBackground, False)
            self.setStyleSheet("""
                QWidget {
                    background-color: #ffffff;
                    border-radius: 8px;
                }
            """)
            self.resize_grip.show()
        else:
            self.setWindowFlags(Qt.Window)
            self.setFixedSize(400, 300)
            self.mode_action.setText('切换到悬浮窗模式')
            self.setStyleSheet("""
                QWidget {
                    background-color: #ffffff;
                }
            """)
            self.resize_grip.hide()
        
        self._center_window()
        self.show()
    
    def _toggle_window_mode(self):
        """切换窗口模式"""
        if self.window_mode == self.MODE_FLOAT:
            self.window_mode = self.MODE_NORMAL
        else:
            self.window_mode = self.MODE_FLOAT
        self._update_window_mode()
    
    def _center_window(self):
        """窗口居中"""
        screen = QApplication.primaryScreen().geometry()
        window = self.geometry()
        x = (screen.width() - window.width()) // 2
        y = (screen.height() - window.height()) // 2
        self.move(x, y)
    
    def _update_data(self):
        """更新所有数据（每秒调用）"""
        temp, is_estimate = self.temp_monitor.get_temperature()
        usage = self.temp_monitor.get_cpu_usage()
        freq = self.temp_monitor.get_cpu_freq()
        memory = self.temp_monitor.get_memory_percent()
        
        self._update_temp_display(temp, is_estimate)
        self._update_info_line(usage, freq, memory)
        self._update_chart(temp)
        self._update_memory_bar(memory)
        self._check_alarm(temp)
        self._update_tray_icon(temp)
        
        self._write_log_if_needed(temp, usage, freq, memory)
    
    def _update_temp_display(self, temp: float, is_estimate: bool):
        """更新温度显示"""
        self.temp_label.setText(f'{temp:.1f}°C')
        
        if is_estimate:
            self.estimate_label.setText('(估算)')
        else:
            self.estimate_label.setText('')
        
        if temp < 60:
            color = '#4ade80'
        elif temp < 75:
            color = '#fb923c'
        else:
            color = '#ef4444'
        
        self.temp_label.setStyleSheet(f'color: {color};')
        
        if temp > 75:
            self._should_pulse = True
        else:
            self._should_pulse = False
            self._pulse_scale = 1.0
            self.temp_label.setTransform(None)
    
    def _update_pulse(self):
        """更新脉冲动画"""
        if not hasattr(self, '_should_pulse') or not self._should_pulse:
            return
        
        if self._pulse_direction > 0:
            self._pulse_scale += 0.02
            if self._pulse_scale >= 1.1:
                self._pulse_scale = 1.1
                self._pulse_direction = -1
        else:
            self._pulse_scale -= 0.02
            if self._pulse_scale <= 1.0:
                self._pulse_scale = 1.0
                self._pulse_direction = 1
        
        from PyQt5.QtGui import QTransform
        transform = QTransform()
        cx = self.temp_label.width() / 2
        cy = self.temp_label.height() / 2
        transform.translate(cx, cy)
        transform.scale(self._pulse_scale, self._pulse_scale)
        transform.translate(-cx, -cy)
        self.temp_label.setTransform(transform)
    
    def _update_info_line(self, usage: float, freq: float, memory: float):
        """更新信息行"""
        freq_str = f'{freq:.0f}' if freq > 0 else '--'
        self.info_label.setText(
            f'使用率 {usage:.0f}% | 频率 {freq_str} MHz | 内存 {memory:.0f}%'
        )
    
    def _update_chart(self, temp: float):
        """更新折线图"""
        self.temp_history.append(temp)
        if len(self.temp_history) > self.max_history:
            self.temp_history.pop(0)
        self.chart_widget.update_data(temp)
    
    def _update_memory_bar(self, memory: float):
        """更新内存进度条"""
        max_width = 240
        width = int(max_width * (memory / 100.0))
        width = max(0, min(width, max_width))
        
        self.memory_bar.setFixedWidth(width)
        
        if memory < 60:
            color = '#4ade80'
        elif memory < 80:
            color = '#fb923c'
        else:
            color = '#ef4444'
        
        self.memory_bar.setStyleSheet(f"""
            QLabel {{
                background-color: {color};
                border-radius: 3px;
            }}
        """)
    
    def _check_alarm(self, temp: float):
        """检查告警状态"""
        if temp >= self.alarm_threshold:
            if not self.is_in_alarm:
                self.is_in_alarm = True
                self.has_shown_recovery = False
                
                if not self.has_shown_alarm:
                    self._show_alarm_notification(temp)
                    self.has_shown_alarm = True
                
                self._update_border(True)
        elif temp < 70:
            if self.is_in_alarm:
                self.is_in_alarm = False
                self.has_shown_alarm = False
                
                if not self.has_shown_recovery:
                    self._show_recovery_notification()
                    self.has_shown_recovery = True
                
                self._update_border(False)
    
    def _update_border(self, is_alarm: bool):
        """更新窗口边框"""
        if is_alarm:
            if self.window_mode == self.MODE_FLOAT:
                self.setStyleSheet("""
                    QWidget {
                        background-color: #ffffff;
                        border: 2px solid #ef4444;
                        border-radius: 8px;
                    }
                """)
            else:
                self.setStyleSheet("""
                    QWidget {
                        background-color: #ffffff;
                        border: 2px solid #ef4444;
                    }
                """)
        else:
            if self.window_mode == self.MODE_FLOAT:
                self.setStyleSheet("""
                    QWidget {
                        background-color: #ffffff;
                        border-radius: 8px;
                    }
                """)
            else:
                self.setStyleSheet("""
                    QWidget {
                        background-color: #ffffff;
                    }
                """)
    
    def _show_alarm_notification(self, temp: float):
        """显示告警通知"""
        if self.tray_icon.supportsMessages():
            self.tray_icon.showMessage(
                'CPU 温度告警',
                f'CPU 温度过高：{temp:.1f}°C',
                QSystemTrayIcon.Critical,
                3000
            )
    
    def _show_recovery_notification(self):
        """显示恢复通知"""
        if self.tray_icon.supportsMessages():
            self.tray_icon.showMessage(
                'CPU 温度恢复',
                '温度已恢复正常',
                QSystemTrayIcon.Information,
                3000
            )
    
    def _update_tray_icon(self, temp: float):
        """更新托盘图标"""
        self.tray_icon.update_temperature(temp, self.is_in_alarm)
    
    def _write_log_if_needed(self, temp: float, usage: float, freq: float, memory: float):
        """如果需要，写入日志（每 10 秒）"""
        current_time = QDateTime.currentDateTime()
        if self._last_log_time.secsTo(current_time) >= 10:
            self._write_log(temp, usage, freq, memory)
            self._last_log_time = current_time
    
    def _write_log(self, temp: float, usage: float, freq: float, memory: float):
        """写入 CSV 日志"""
        try:
            log_file = os.path.join(os.getcwd(), 'cpu_temp_log.csv')
            file_exists = os.path.exists(log_file)
            
            with open(log_file, 'a', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                
                if not file_exists:
                    writer.writerow(['时间戳', '温度(°C)', '使用率(%)', '频率(MHz)', '内存(%)'])
                
                timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                writer.writerow([timestamp, f'{temp:.1f}', f'{usage:.0f}', f'{freq:.0f}', f'{memory:.0f}'])
        except Exception:
            pass
    
    def _open_log_folder(self):
        """打开日志文件夹"""
        log_dir = os.getcwd()
        try:
            if platform.system() == 'Windows':
                os.startfile(log_dir)
            elif platform.system() == 'Darwin':
                os.system(f'open "{log_dir}"')
            else:
                os.system(f'xdg-open "{log_dir}"')
        except Exception as e:
            QMessageBox.information(self, '日志文件夹', f'日志文件位于: {log_dir}')
    
    def _show_threshold_dialog(self):
        """显示阈值设置对话框"""
        dialog = ThresholdDialog(self.alarm_threshold, self)
        if dialog.exec_() == QDialog.Accepted:
            self.alarm_threshold = dialog.get_threshold()
    
    def _show_context_menu(self, pos: QPoint):
        """显示右键菜单"""
        self.tray_menu.exec_(self.mapToGlobal(pos))
    
    def _on_tray_activated(self, reason):
        """托盘图标激活事件"""
        if reason == QSystemTrayIcon.Trigger:
            if self.isVisible():
                self.hide()
            else:
                self.show()
                self.raise_()
    
    def _exit_app(self):
        """退出应用"""
        self.tray_icon.hide()
        QApplication.quit()
    
    def closeEvent(self, event):
        """关闭事件 - 最小化到托盘"""
        event.ignore()
        self.hide()
    
    def mousePressEvent(self, event):
        """鼠标按下事件 - 开始拖拽"""
        if event.button() == Qt.LeftButton:
            if self.window_mode == self.MODE_FLOAT:
                self._is_dragging = True
                self._drag_position = event.globalPos() - self.frameGeometry().topLeft()
                event.accept()
    
    def mouseMoveEvent(self, event):
        """鼠标移动事件 - 拖拽窗口"""
        if self._is_dragging and self.window_mode == self.MODE_FLOAT:
            self.move(event.globalPos() - self._drag_position)
            event.accept()
    
    def mouseReleaseEvent(self, event):
        """鼠标释放事件 - 结束拖拽"""
        self._is_dragging = False
    
    def resizeEvent(self, event):
        """调整大小事件 - 更新 resize grip 位置"""
        self.resize_grip.move(
            self.width() - self.resize_grip.width(),
            self.height() - self.resize_grip.height()
        )
        super().resizeEvent(event)


# =============================================================================
# 主程序入口
# =============================================================================
def main():
    """程序入口"""
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
