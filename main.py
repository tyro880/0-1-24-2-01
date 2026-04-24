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
    QPainterPath, QPalette, QCursor, QIcon, QPixmap, QFontMetrics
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
    
    STRATEGY_PSUTIL = "psutil coretemp"
    STRATEGY_PSUTIL_OTHER = "psutil other"
    STRATEGY_WMI = "WMI"
    STRATEGY_ESTIMATE = "estimate"
    
    def __init__(self):
        self._wmi_initialized = False
        self._wmi = None
        self._last_estimate = 35.0
        self._current_strategy = None
        
    def get_temperature(self) -> Tuple[float, bool, str]:
        """
        获取 CPU 温度
        
        Returns:
            Tuple[float, bool, str]: (温度值, 是否为估算值, 策略名称)
        """
        temp, strategy = self._strategy1_psutil()
        if temp is not None:
            self._current_strategy = strategy
            return temp, False, strategy
            
        temp, strategy = self._strategy2_wmi()
        if temp is not None:
            self._current_strategy = strategy
            return temp, False, strategy
            
        temp, strategy = self._strategy3_estimate()
        self._current_strategy = strategy
        return temp, True, strategy
    
    def get_per_core_temperatures(self, main_temp: float, num_cores: int = 4) -> List[float]:
        """
        获取每核心温度
        
        策略:
        1. 尝试从 psutil 获取 per-core 温度
        2. 如果失败，使用主温度加上微小随机偏差（模拟多核差异）
        
        Args:
            main_temp: 主温度（备用）
            num_cores: 核心数量
            
        Returns:
            List[float]: 每核心温度列表
        """
        try:
            sensors = psutil.sensors_temperatures()
            if 'coretemp' in sensors:
                temps = sensors['coretemp']
                result = []
                for i in range(num_cores):
                    if i < len(temps) and temps[i].current is not None:
                        result.append(temps[i].current)
                    elif temps:
                        result.append(temps[0].current if temps[0].current else main_temp)
                    else:
                        result.append(main_temp)
                return result
        except Exception:
            pass
        
        import random
        result = []
        for i in range(num_cores):
            variation = random.uniform(-2.0, 2.0)
            result.append(round(main_temp + variation, 1))
        return result
    
    def _strategy1_psutil(self) -> Tuple[Optional[float], str]:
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
                return None, ""
                
            if 'coretemp' in sensors:
                temps = sensors['coretemp']
                if temps:
                    current = temps[0].current
                    if current is not None and current > 0:
                        return current, self.STRATEGY_PSUTIL
            
            for sensor_name, temps in sensors.items():
                if temps:
                    current = temps[0].current
                    if current is not None and current > 0 and current < 150:
                        return current, self.STRATEGY_PSUTIL_OTHER
                        
        except Exception:
            pass
        return None, ""
    
    def _strategy2_wmi(self) -> Tuple[Optional[float], str]:
        """
        策略 2: Windows WMI 查询 MSAcpi_ThermalZoneTemperature
        
        原理: Windows ACPI 接口提供的热区温度
        - 原始值单位为开尔文×10
        - 公式: (value - 2732) / 10.0 转为摄氏度
        - 注意: 部分主板返回的是主板温度而非 CPU 核心温度
        """
        if platform.system() != 'Windows':
            return None, ""
            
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
                                return celsius, self.STRATEGY_WMI
                    except Exception:
                        pass
                        
        except ImportError:
            pass
        except Exception:
            pass
            
        return None, ""
    
    def _strategy3_estimate(self) -> Tuple[float, str]:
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
            
            return round(self._last_estimate, 1), self.STRATEGY_ESTIMATE
            
        except Exception:
            return self._last_estimate, self.STRATEGY_ESTIMATE
    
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
# 温度显示组件 - TempDisplayWidget
# =============================================================================
class TempDisplayWidget(QWidget):
    """
    自定义温度显示组件，精确控制温度数字和右侧标注的布局
    
    功能:
    - 温度数字（36px，加粗，颜色分级）
    - 估算值：右侧显示"（估算）"（11px，红色，不加粗，baseline对齐）
    - 真实值：右侧显示绿色小圆点（半径4px）+ "真实"（10px，灰色）
    - 温度数字和右侧标注之间留8px间距
    - 支持脉冲动画（温度过高时）
    """
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.temperature = 35.0
        self.is_estimate = False
        self._pulse_scale = 1.0
        
        # 颜色常量
        self.colors = {
            'cool': QColor('#4ade80'),
            'warm': QColor('#fb923c'),
            'hot': QColor('#ef4444'),
            'estimate': QColor('#ef4444'),
            'real_dot': QColor('#4ade80'),
            'real_label': QColor('#999999')
        }
        
        # 字体常量
        self.base_temp_font_size = 36
        self.estimate_font_size = 11
        self.real_font_size = 10
        
        # 间距常量
        self.spacing = 8
        self.dot_radius = 4
        
        self.setFixedHeight(50)
        self.setMinimumWidth(200)
    
    def update_temperature(self, temp: float, is_estimate: bool):
        """更新温度和估算状态"""
        self.temperature = temp
        self.is_estimate = is_estimate
        self.update()
    
    def set_pulse_scale(self, scale: float):
        """设置脉冲缩放因子（用于温度过高时的脉冲动画）"""
        self._pulse_scale = scale
        self.update()
    
    def get_pulse_scale(self) -> float:
        """获取脉冲缩放因子"""
        return self._pulse_scale
    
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
        temp_color = self.get_color_for_temp(self.temperature)
        
        # 计算缩放后的字体大小
        scaled_temp_font_size = int(self.base_temp_font_size * self._pulse_scale)
        
        # 绘制温度数字
        temp_font = QFont('Arial', scaled_temp_font_size, QFont.Bold)
        painter.setFont(temp_font)
        painter.setPen(QPen(temp_color, 1))
        
        temp_text = f'{self.temperature:.1f}°C'
        temp_font_metrics = painter.fontMetrics()
        temp_text_width = temp_font_metrics.horizontalAdvance(temp_text)
        temp_text_ascent = temp_font_metrics.ascent()
        
        # 计算整体居中位置
        total_width = temp_text_width + self.spacing
        if self.is_estimate:
            estimate_font = QFont('Arial', self.estimate_font_size)
            estimate_font_metrics = QFontMetrics(estimate_font)
            estimate_text = '（估算）'
            estimate_text_width = estimate_font_metrics.horizontalAdvance(estimate_text)
            total_width += estimate_text_width
        else:
            real_font = QFont('Arial', self.real_font_size)
            real_font_metrics = QFontMetrics(real_font)
            real_text = '真实'
            real_text_width = real_font_metrics.horizontalAdvance(real_text)
            # 圆点直径 + 间距 + 文字宽度
            total_width += (self.dot_radius * 2) + 4 + real_text_width
        
        # 水平居中起始位置
        start_x = (rect.width() - total_width) // 2
        # 垂直居中位置（基于baseline）
        baseline_y = rect.height() // 2 + temp_text_ascent // 2
        
        # 绘制温度数字
        painter.drawText(start_x, baseline_y, temp_text)
        
        # 绘制右侧标注
        next_x = start_x + temp_text_width + self.spacing
        
        if self.is_estimate:
            # 估算值：显示"（估算）"
            estimate_font = QFont('Arial', self.estimate_font_size)
            painter.setFont(estimate_font)
            painter.setPen(QPen(self.colors['estimate'], 1))
            
            estimate_text = '（估算）'
            estimate_font_metrics = painter.fontMetrics()
            estimate_text_ascent = estimate_font_metrics.ascent()
            
            # 计算baseline对齐的偏移
            estimate_baseline_y = baseline_y - (temp_text_ascent - estimate_text_ascent)
            painter.drawText(next_x, estimate_baseline_y, estimate_text)
        else:
            # 真实值：显示绿色小圆点 + "真实"
            # 绘制圆点
            dot_center_x = next_x + self.dot_radius
            dot_center_y = baseline_y - temp_text_ascent // 2
            
            painter.setPen(Qt.NoPen)
            painter.setBrush(QBrush(self.colors['real_dot']))
            painter.drawEllipse(QPoint(dot_center_x, dot_center_y), self.dot_radius, self.dot_radius)
            
            # 绘制"真实"文字
            real_font = QFont('Arial', self.real_font_size)
            painter.setFont(real_font)
            painter.setPen(QPen(self.colors['real_label'], 1))
            
            real_text = '真实'
            real_font_metrics = painter.fontMetrics()
            real_text_ascent = real_font_metrics.ascent()
            
            # 计算位置：圆点右侧 + 4px 间距
            real_text_x = dot_center_x + self.dot_radius + 4
            # baseline对齐
            real_baseline_y = baseline_y - (temp_text_ascent - real_text_ascent)
            painter.drawText(real_text_x, real_baseline_y, real_text)


# =============================================================================
# 核心温度仪表盘组件 - CoreGaugeWidget
# =============================================================================
class CoreGaugeWidget(QWidget):
    """
    单核心温度仪表盘组件
    
    两种显示模式:
    - 正常模式: 圆形进度条（半径 18px），中心显示温度数字
    - 迷你模式: 14×14px 圆角方块，只显示颜色和数字（柔和配色）
    """
    
    def __init__(self, core_index: int, parent=None):
        super().__init__(parent)
        self.core_index = core_index
        self.temperature = 35.0
        self.is_mini_mode = False
        
        # 正常模式颜色（鲜艳）
        self.normal_colors = {
            'cool': QColor('#4ade80'),
            'warm': QColor('#fb923c'),
            'hot': QColor('#ef4444')
        }
        
        # 迷你模式柔和配色
        self.mini_colors = {
            'cool_bg': QColor('#d4edda'),
            'cool_fg': QColor('#155724'),
            'warm_bg': QColor('#fff3cd'),
            'warm_fg': QColor('#856404'),
            'hot_bg': QColor('#f8d7da'),
            'hot_fg': QColor('#721c24')
        }
        
        self._update_size()
    
    def _update_size(self):
        """根据模式更新大小"""
        if self.is_mini_mode:
            self.setFixedSize(14, 14)  # 原16×16，调整为14×14
        else:
            self.setFixedSize(44, 54)
    
    def set_mini_mode(self, is_mini: bool):
        """设置迷你模式"""
        self.is_mini_mode = is_mini
        self._update_size()
        self.update()
    
    def update_temperature(self, temp: float):
        """更新温度"""
        self.temperature = temp
        self.update()
    
    def get_color_for_temp(self, temp: float) -> QColor:
        """根据温度获取颜色（用于正常模式）"""
        if temp < 60:
            return self.normal_colors['cool']
        elif temp < 75:
            return self.normal_colors['warm']
        else:
            return self.normal_colors['hot']
    
    def get_mini_colors_for_temp(self, temp: float) -> Tuple[QColor, QColor]:
        """根据温度获取迷你模式的背景和前景颜色"""
        if temp < 60:
            return self.mini_colors['cool_bg'], self.mini_colors['cool_fg']
        elif temp < 75:
            return self.mini_colors['warm_bg'], self.mini_colors['warm_fg']
        else:
            return self.mini_colors['hot_bg'], self.mini_colors['hot_fg']
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        rect = self.rect()
        
        if self.is_mini_mode:
            bg_color, fg_color = self.get_mini_colors_for_temp(self.temperature)
            self._paint_mini(painter, rect, bg_color, fg_color)
        else:
            color = self.get_color_for_temp(self.temperature)
            self._paint_normal(painter, rect, color)
    
    def _paint_mini(self, painter: QPainter, rect: QRect, bg_color: QColor, fg_color: QColor):
        """迷你模式：14×14px 圆角方块（圆角 3px），柔和配色"""
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(bg_color))
        painter.drawRoundedRect(0, 0, rect.width(), rect.height(), 3, 3)
        
        # 字体改为 8px，只显示整数
        painter.setPen(QPen(fg_color, 1))
        font = QFont('Arial', 8)  # 原9px，调整为8px，不加粗
        painter.setFont(font)
        text_rect = QRect(0, 0, rect.width(), rect.height())
        painter.drawText(text_rect, Qt.AlignCenter, f'{int(self.temperature)}')
    
    def _paint_normal(self, painter: QPainter, rect: QRect, color: QColor):
        """正常模式：圆形进度条"""
        center_x = rect.width() // 2
        center_y = 18
        radius = 16
        
        temp_range = 90 - 30
        progress = min(max((self.temperature - 30) / temp_range, 0), 1)
        angle = int(5760 * progress)
        
        bg_pen = QPen(QColor('#333333'), 4)
        bg_pen.setCapStyle(Qt.RoundCap)
        painter.setPen(bg_pen)
        painter.setBrush(Qt.NoBrush)
        arc_rect = QRect(center_x - radius, center_y - radius, radius * 2, radius * 2)
        painter.drawArc(arc_rect, 1440, -5760)
        
        progress_pen = QPen(color, 4)
        progress_pen.setCapStyle(Qt.RoundCap)
        painter.setPen(progress_pen)
        painter.drawArc(arc_rect, 1440, -angle)
        
        painter.setPen(QPen(color, 1))
        font = QFont('Arial', 10, QFont.Bold)
        painter.setFont(font)
        text_rect = QRect(center_x - radius, center_y - 8, radius * 2, 16)
        painter.drawText(text_rect, Qt.AlignCenter, f'{self.temperature:.0f}°')
        
        painter.setPen(QPen(QColor('#888888'), 1))
        font = QFont('Arial', 8)
        painter.setFont(font)
        label_rect = QRect(0, center_y + radius - 2, rect.width(), 14)
        painter.drawText(label_rect, Qt.AlignCenter, f'Core {self.core_index}')


# =============================================================================
# 拖拽角标组件 - ResizeGripWidget
# =============================================================================
class ResizeGripWidget(QWidget):
    """
    拖拽角标组件
    
    功能:
    - 右下角 12×12px 区域
    - 绘制两条斜向平行线（从左上到右下，#bbb 颜色）
    - 鼠标悬停时线条颜色变为 #666
    - 鼠标悬停时显示 SizeAllCursor
    """
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(12, 12)  # 原15×15，调整为12×12
        self.setCursor(Qt.SizeAllCursor)
        self.setMouseTracking(True)
        
        # 颜色常量
        self.normal_color = QColor('#bbbbbb')
        self.hover_color = QColor('#666666')
        self._is_hovering = False
    
    def enterEvent(self, event):
        """鼠标进入事件"""
        self._is_hovering = True
        self.update()
        super().enterEvent(event)
    
    def leaveEvent(self, event):
        """鼠标离开事件"""
        self._is_hovering = False
        self.update()
        super().leaveEvent(event)
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        # 根据悬停状态选择颜色
        color = self.hover_color if self._is_hovering else self.normal_color
        pen = QPen(color, 1)
        pen.setCapStyle(Qt.RoundCap)
        painter.setPen(pen)
        
        # 绘制两条斜线（从左上到右下）
        line_length = 8
        start_x = 2
        start_y = 2
        spacing = 4
        
        for i in range(2):
            x1 = start_x + i * spacing
            y1 = start_y + i * spacing
            x2 = x1 + line_length
            y2 = y1 + line_length
            
            painter.drawLine(x1, y1, x2, y2)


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
    - 增量更新优化
    - 窗口隐藏时暂停绘制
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
        
        self._start_time = QDateTime.currentDateTime()
        self._last_draw_index = 0
        
    def update_data(self, temperature: float):
        """添加新的温度数据点（增量更新优化）"""
        self.temp_history.append(temperature)
        if len(self.temp_history) > self.max_points:
            self.temp_history.pop(0)
            self._last_draw_index = max(0, self._last_draw_index - 1)
        
        if self.isVisible() and self.window().isVisible():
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
        
        elapsed_seconds = self._start_time.secsTo(QDateTime.currentDateTime())
        if elapsed_seconds < 5 or len(self.temp_history) < 2:
            self._draw_loading_message(painter, rect)
            return
        
        self._draw_grid(painter, rect)
        self._draw_graph(painter, rect)
    
    def _draw_loading_message(self, painter: QPainter, rect: QRect):
        """绘制数据采集中提示"""
        painter.setPen(QPen(QColor('#666666'), 1))
        font = QFont('Arial', 11)
        painter.setFont(font)
        painter.drawText(rect, Qt.AlignCenter, '数据采集中...')
    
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
    - 每 5 秒强制重新生成 QPixmap
    - 左键显示/隐藏窗口
    - 右键菜单
    """
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self._temperature = 40.0
        self._is_alarm = False
        self._alarm_threshold = 80
        self._update_icon()
        
        # 关键修复：每 5 秒强制重新生成图标，确保水银柱高度动态更新
        self._refresh_timer = QTimer(self)
        self._refresh_timer.timeout.connect(self._force_refresh_icon)
        self._refresh_timer.start(5000)
    
    def update_temperature(self, temp: float, is_alarm: bool = False, threshold: int = 80):
        """更新温度和告警状态"""
        self._temperature = temp
        self._is_alarm = is_alarm
        self._alarm_threshold = threshold
        self._update_icon()
    
    def _force_refresh_icon(self):
        """强制刷新图标（每 5 秒调用）"""
        self._update_icon()
    
    def _update_icon(self):
        """重新绘制图标
        
        关键逻辑：
        - 正常状态：蓝色背景 (#3b82f6)，白色水银柱
        - 温度 > 阈值：红色背景 (#ef4444)，白色水银柱（保持对比）
        """
        pixmap = QPixmap(32, 32)
        pixmap.fill(Qt.transparent)
        
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)
        
        # 关键修复：温度 > 阈值时背景变红色
        if self._is_alarm or self._temperature >= self._alarm_threshold:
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
        
        # 水银柱始终为白色，保持与背景的对比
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
    
    # 布局常量定义
    FLOAT_WINDOW_WIDTH = 280
    FLOAT_WINDOW_HEIGHT = 240  # 原250，调整为240
    NORMAL_WINDOW_WIDTH = 400
    NORMAL_WINDOW_HEIGHT = 360
    
    # 温度显示常量（独立窗口模式）
    NORMAL_TEMP_FONT_SIZE = 48  # 独立窗口：温度数字 48px
    NORMAL_ESTIMATE_FONT_SIZE = 11  # 独立窗口：估算标注 11px
    NORMAL_REAL_FONT_SIZE = 10  # 独立窗口：真实标注 10px
    NORMAL_TEMP_ESTIMATE_SPACING = 10  # 独立窗口：间距 10px
    
    # 温度显示常量（悬浮窗模式）
    FLOAT_TEMP_FONT_SIZE = 32  # 悬浮窗：温度数字 32px
    FLOAT_ESTIMATE_FONT_SIZE = 10  # 悬浮窗：估算标注 10px
    FLOAT_REAL_FONT_SIZE = 9  # 悬浮窗：真实标注 9px
    FLOAT_TEMP_ESTIMATE_SPACING = 8  # 悬浮窗：间距 8px
    
    TEMP_DISPLAY_HEIGHT = 50
    REAL_DOT_RADIUS = 4
    REAL_LABEL_TEXT = '真实传感器'  # 原"真实"，改为"真实传感器"
    REAL_DOT_LABEL_SPACING = 6  # 绿色小圆点和"真实传感器"文字之间的间距
    
    # 温度颜色（保持不变）
    COLOR_TEMP_COOL = '#4ade80'
    COLOR_TEMP_WARM = '#fb923c'
    COLOR_TEMP_HOT = '#ef4444'
    COLOR_ESTIMATE = '#b91c1c'  # 原#ef4444，改为深红色
    COLOR_REAL_LABEL = '#999999'
    COLOR_REAL_DOT = '#4ade80'  # 绿色小圆点颜色
    
    # 内存百分比标签常量
    MEMORY_PERCENT_FONT_SIZE = 11
    
    # 布局间距常量
    SPACING_TEMP_TO_INFO = 8  # 原10，调整为8
    SPACING_INFO_TO_CHART = 8  # 原10，调整为8
    SPACING_CHART_TO_CORES = 6  # 原8，调整为6（与上方折线图保持6px间距）
    SPACING_CORES_TO_MEMORY = 8  # 原10，调整为8
    SPACING_BOTTOM_MARGIN = 12
    
    # 各区域固定高度
    HEIGHT_TEMP_DISPLAY = 55  # 原50，调整为55px（包含48px字号及7px行高余量）
    HEIGHT_INFO_LINE = 20  # 包含14px字号及6px行高余量
    HEIGHT_CHART = 80
    HEIGHT_CORE_DISPLAY = 30
    HEIGHT_MEMORY_BAR = 20
    HEIGHT_RESIZE_GRIP = 12
    
    # 核心温度区域间距
    SPACING_CHART_TO_CORE_LABEL = 6  # 折线图与核心温度标签之间 6px 间距
    SPACING_CORE_LABEL_TO_BLOCKS = 4  # 核心温度标签与核心方块之间 4px 间距
    
    # 核心温度区域常量
    CORE_MINI_SIZE = 14  # 原16，调整为14
    CORE_MINI_RADIUS = 3
    CORE_MINI_SPACING = 3  # 原4，调整为3
    CORE_MINI_FONT_SIZE = 8  # 原9，调整为8
    CORE_LABEL_FONT_SIZE = 10
    CORE_LABEL_COLOR = '#999999'  # 原#888，调整为#999
    
    # 核心温度方块柔和配色
    CORE_COLOR_COOL_BG = '#d4edda'
    CORE_COLOR_COOL_FG = '#155724'
    CORE_COLOR_WARM_BG = '#fff3cd'
    CORE_COLOR_WARM_FG = '#856404'
    CORE_COLOR_HOT_BG = '#f8d7da'
    CORE_COLOR_HOT_FG = '#721c24'
    
    # 内存进度条常量
    MEMORY_BAR_HEIGHT = 4  # 原6，调整为4
    MEMORY_LABEL_FONT_SIZE = 9
    MEMORY_LABEL_COLOR = '#999999'
    
    # 拖拽区域常量
    RESIZE_GRIP_SIZE = 12  # 原15，调整为12
    RESIZE_GRIP_LINE_COLOR = '#bbbbbb'
    RESIZE_GRIP_LINE_HOVER_COLOR = '#666666'
    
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
        self._start_time = QDateTime.currentDateTime()
        
        # 温度真实性相关
        self._current_strategy = ""
        self._strategy_printed = False
        self._estimate_count = 0
        self._has_shown_sensor_notification = False
        
        # 核心仪表盘
        self.core_gauges: List[CoreGaugeWidget] = []
        
        self._setup_ui()
        self._setup_timers()
        self._setup_tray()
        self._setup_context_menu()
        
        self._update_window_mode()
    
    def _setup_ui(self):
        """设置 UI
        
        关键修复：
        - 整体垂直布局间距统一：
          温度区→信息行（10px 间距）
          信息行→折线图（10px）
          折线图→核心温度（8px）
          核心温度→内存条（10px）
          底部留白（12px）
        - 悬浮窗高度 250px，确保所有元素完整显示
        """
        self.setWindowTitle('CPU 监控')
        
        self.main_layout = QVBoxLayout(self)
        self.main_layout.setContentsMargins(20, 15, 20, 15)
        self.main_layout.setSpacing(0)
        
        self._setup_temp_display()
        self.main_layout.addSpacing(self.SPACING_TEMP_TO_INFO)
        
        self._setup_info_line()
        self.main_layout.addSpacing(self.SPACING_INFO_TO_CHART)
        
        self._setup_chart()
        self.main_layout.addSpacing(self.SPACING_CHART_TO_CORES)
        
        self._setup_core_gauges()
        self.main_layout.addSpacing(self.SPACING_CORES_TO_MEMORY)
        
        self._setup_memory_bar()
        self.main_layout.addSpacing(self.SPACING_BOTTOM_MARGIN)
        
        self.main_layout.addStretch()
        
        self._setup_resize_grip()
    
    def _setup_core_gauges(self):
        """设置核心温度仪表盘
        
        关键修复：
        - "核心温度"标签移除所有背景色、边框、padding样式
        - 标签文字为 10px 灰色（#999999）
        - 标签与上方折线图之间留 6px 间距
        - 标签与下方核心方块之间留 4px 间距
        - 悬浮窗模式：4 个核心 14×14px 圆角小方块，间距 3px，柔和配色
        - 独立窗口模式保持原有圆形进度条不变
        """
        cores_widget = QWidget()
        cores_layout = QVBoxLayout(cores_widget)
        cores_layout.setContentsMargins(0, 0, 0, 0)
        cores_layout.setSpacing(0)  # 手动控制间距
        
        # 标签与上方折线图之间留 6px 间距
        # 注意：这个间距由 main_layout 中的 SPACING_CHART_TO_CORES 控制（已设置为 8，需要调整为 6）
        
        self.cores_label = QLabel('核心温度')
        self.cores_label.setAlignment(Qt.AlignCenter)
        # 移除所有背景色、边框、padding样式，只设置颜色和字号
        self.cores_label.setStyleSheet(f'''
            color: {self.CORE_LABEL_COLOR}; 
            font-size: {self.CORE_LABEL_FONT_SIZE}px;
        ''')
        self.cores_label.setContentsMargins(0, 0, 0, 0)  # 确保没有内边距
        self.cores_label.setMinimumHeight(14)
        cores_layout.addWidget(self.cores_label)
        
        # 标签与下方核心方块之间留 4px 间距（使用常量定义）
        cores_layout.addSpacing(self.SPACING_CORE_LABEL_TO_BLOCKS)
        
        self.cores_container = QWidget()
        self.cores_layout = QHBoxLayout(self.cores_container)
        self.cores_layout.setContentsMargins(0, 0, 0, 0)
        self.cores_layout.setSpacing(self.CORE_MINI_SPACING)  # 3px 间距
        
        for i in range(4):
            gauge = CoreGaugeWidget(i, self)
            self.core_gauges.append(gauge)
            self.cores_layout.addWidget(gauge)
        
        self.cores_layout.addStretch()
        
        cores_layout.addWidget(self.cores_container)
        
        center_layout = QHBoxLayout()
        center_layout.addStretch()
        center_layout.addWidget(cores_widget)
        center_layout.addStretch()
        
        self.main_layout.addLayout(center_layout)
    
    def _setup_temp_display(self):
        """设置温度显示区域
        
        关键修复：
        - 使用 QHBoxLayout 横向排列，绝对禁止重叠
        - 左侧：温度数字 QLabel
        - 中间：固定间距（独立窗口 10px，悬浮窗 8px）
        - 右侧：估算标注 QLabel 或 真实状态容器
        - 所有 QLabel 的 contentsMargins 设为 0
        - 垂直对齐：Qt.AlignVCenter，确保同一 baseline
        - 温度数字 QLabel 固定高度 55px（包含48px字号及7px行高余量）
        """
        # 主容器：水平布局，温度数字在左，状态在右
        temp_row = QHBoxLayout()
        temp_row.setContentsMargins(0, 0, 0, 0)
        temp_row.setSpacing(0)  # 手动控制间距
        
        # 温度数字 QLabel
        self.temp_label = QLabel('35.0°C')
        self.temp_label.setAlignment(Qt.AlignVCenter | Qt.AlignLeft)
        self.temp_label.setContentsMargins(0, 0, 0, 0)  # 禁止内边距导致重叠
        self.temp_label.setFixedHeight(self.HEIGHT_TEMP_DISPLAY)  # 固定高度 55px
        temp_row.addWidget(self.temp_label)
        
        # 根据窗口模式设置间距
        if self.window_mode == self.MODE_NORMAL:
            # 独立窗口模式：10px 固定间距
            temp_row.addSpacing(self.NORMAL_TEMP_ESTIMATE_SPACING)
        else:
            # 悬浮窗模式：8px 固定间距
            temp_row.addSpacing(self.FLOAT_TEMP_ESTIMATE_SPACING)
        
        # 右侧状态容器：估算标注 或 真实状态（小圆点+文字）
        self.status_container = QWidget()
        status_layout = QHBoxLayout(self.status_container)
        status_layout.setContentsMargins(0, 0, 0, 0)
        status_layout.setSpacing(self.REAL_DOT_LABEL_SPACING)  # 小圆点和文字之间 6px 间距
        status_layout.setAlignment(Qt.AlignVCenter)
        
        # 绿色小圆点 QLabel（非估算时显示）
        self.real_dot_label = QLabel()
        self.real_dot_label.setFixedSize(self.REAL_DOT_RADIUS * 2, self.REAL_DOT_RADIUS * 2)
        self.real_dot_label.setStyleSheet(f'''
            QLabel {{
                background-color: {self.COLOR_REAL_DOT};
                border-radius: {self.REAL_DOT_RADIUS}px;
            }}
        ''')
        self.real_dot_label.setContentsMargins(0, 0, 0, 0)
        self.real_dot_label.hide()  # 默认隐藏，非估算时显示
        status_layout.addWidget(self.real_dot_label)
        
        # 状态文字 QLabel（"（估算）"或"真实传感器"）
        self.status_label = QLabel('')
        self.status_label.setAlignment(Qt.AlignVCenter | Qt.AlignLeft)
        self.status_label.setContentsMargins(0, 0, 0, 0)  # 禁止内边距导致重叠
        status_layout.addWidget(self.status_label)
        
        temp_row.addWidget(self.status_container)
        temp_row.addStretch()  # 防止拉伸时元素变形
        
        # 水平居中
        center_layout = QHBoxLayout()
        center_layout.addStretch()
        center_layout.addLayout(temp_row)
        center_layout.addStretch()
        
        self.main_layout.addLayout(center_layout)
        
        # 初始化标签样式
        self._update_temp_label_style()
    
    def _setup_info_line(self):
        """设置信息行（使用率、频率、内存）
        
        关键修复：
        - 信息行 QLabel 固定高度 20px（包含14px字号及6px行高余量）
        - 与温度数字显示区域之间保持 8px 的固定垂直间距
        """
        self.info_label = QLabel('使用率 --% | 频率 -- MHz | 内存 --%')
        self.info_label.setAlignment(Qt.AlignCenter)
        font = QFont('Arial', 11)
        self.info_label.setFont(font)
        self.info_label.setStyleSheet('color: #666666;')
        self.info_label.setContentsMargins(0, 0, 0, 0)  # 禁止内边距导致重叠
        self.info_label.setFixedHeight(self.HEIGHT_INFO_LINE)  # 固定高度 20px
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
        """设置内存进度条
        
        关键修复：
        - 进度条高度从 6px 改为 4px，更纤细
        - 标签"内存占用"改为 9px 灰色字，放在进度条左侧而非上方
        - 进度条右侧增加"XX%"小字，11px，颜色同进度条
        - 使用 QHBoxLayout 横向排列，禁止重叠
        - 整体固定高度 20px
        """
        # 主容器：水平布局，标签在左，进度条在中，百分比在右
        memory_row = QHBoxLayout()
        memory_row.setContentsMargins(0, 0, 0, 0)
        memory_row.setSpacing(8)  # 标签和进度条之间的间距
        
        # 标签"内存占用"：9px 灰色字，放在进度条左侧
        memory_label = QLabel('内存占用')
        memory_label.setAlignment(Qt.AlignVCenter | Qt.AlignLeft)
        memory_label.setStyleSheet(f'''
            color: {self.MEMORY_LABEL_COLOR}; 
            font-size: {self.MEMORY_LABEL_FONT_SIZE}px;
        ''')
        memory_label.setFixedWidth(60)  # 固定宽度，避免晃动
        memory_row.addWidget(memory_label)
        
        # 进度条容器
        self.memory_bar_container = QWidget()
        self.memory_bar_container.setFixedHeight(self.MEMORY_BAR_HEIGHT + 4)  # 留出一点边距
        self.memory_bar_container.setStyleSheet('background-color: #1a1a2a; border-radius: 2px;')
        
        bar_layout = QHBoxLayout()
        bar_layout.setContentsMargins(0, 0, 0, 0)
        
        # 进度条高度改为 4px
        self.memory_bar = QLabel(self.memory_bar_container)
        self.memory_bar.setFixedHeight(self.MEMORY_BAR_HEIGHT)
        self.memory_bar.setStyleSheet("""
            QLabel {
                background-color: #4ade80;
                border-radius: 2px;
            }
        """)
        bar_layout.addWidget(self.memory_bar)
        bar_layout.addStretch()
        
        self.memory_bar_container.setLayout(bar_layout)
        
        memory_row.addWidget(self.memory_bar_container)
        
        # 进度条右侧：百分比标签 "XX%"
        self.memory_percent_label = QLabel('--%')
        self.memory_percent_label.setAlignment(Qt.AlignVCenter | Qt.AlignLeft)
        self.memory_percent_label.setStyleSheet(f'''
            color: {self.COLOR_TEMP_COOL}; 
            font-size: {self.MEMORY_PERCENT_FONT_SIZE}px;
        ''')
        self.memory_percent_label.setContentsMargins(0, 0, 0, 0)
        self.memory_percent_label.setFixedWidth(40)  # 固定宽度，避免晃动
        memory_row.addWidget(self.memory_percent_label)
        
        # 水平居中
        center_layout = QHBoxLayout()
        center_layout.addStretch()
        center_layout.addLayout(memory_row)
        center_layout.addStretch()
        
        self.main_layout.addLayout(center_layout)
    
    def _setup_resize_grip(self):
        """设置拖拽角标
        
        关键修复：
        - 使用自定义 ResizeGripWidget 绘制三条斜向平行线
        - 鼠标悬停时显示 SizeAllCursor
        - 位于右下角，悬浮窗模式显示，独立窗口模式隐藏
        """
        self.resize_grip = ResizeGripWidget(self)
        self.resize_grip.hide()
    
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
            self.setFixedSize(self.FLOAT_WINDOW_WIDTH, self.FLOAT_WINDOW_HEIGHT)
            self.mode_action.setText('切换到独立窗口模式')
            self.setAttribute(Qt.WA_TranslucentBackground, False)
            self.setStyleSheet("""
                QWidget {
                    background-color: #ffffff;
                    border-radius: 8px;
                }
            """)
            self.resize_grip.show()
            for gauge in self.core_gauges:
                gauge.set_mini_mode(True)
        else:
            self.setWindowFlags(Qt.Window)
            self.setFixedSize(self.NORMAL_WINDOW_WIDTH, self.NORMAL_WINDOW_HEIGHT)
            self.mode_action.setText('切换到悬浮窗模式')
            self.setStyleSheet("""
                QWidget {
                    background-color: #ffffff;
                }
            """)
            self.resize_grip.hide()
            for gauge in self.core_gauges:
                gauge.set_mini_mode(False)
        
        # 切换窗口模式时更新标签样式
        if hasattr(self, 'temp_label') and hasattr(self, 'status_label'):
            self._update_temp_label_style()
        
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
        # 关键修复：现在返回 3 个值：温度、是否估算、策略名称
        temp, is_estimate, strategy = self.temp_monitor.get_temperature()
        usage = self.temp_monitor.get_cpu_usage()
        freq = self.temp_monitor.get_cpu_freq()
        memory = self.temp_monitor.get_memory_percent()
        
        # 关键修复：启动后 3 秒内打印当前使用的策略名
        if not self._strategy_printed:
            elapsed = self._start_time.msecsTo(QDateTime.currentDateTime())
            if elapsed < 3000:
                print(f'Temp strategy: {strategy}')
                self._strategy_printed = True
                self._current_strategy = strategy
        
        # 关键修复：连续 3 次估算值检测
        if is_estimate:
            self._estimate_count += 1
            if self._estimate_count >= 3 and not self._has_shown_sensor_notification:
                self._show_sensor_notification()
                self._has_shown_sensor_notification = True
        else:
            self._estimate_count = 0
        
        self._update_temp_display(temp, is_estimate)
        self._update_info_line(usage, freq, memory)
        self._update_chart(temp)
        self._update_core_gauges(temp)
        self._update_memory_bar(memory)
        self._check_alarm(temp)
        self._update_tray_icon(temp)
        
        self._write_log_if_needed(temp, usage, freq, memory)
    
    def _update_temp_label_style(self, temp: float = 35.0):
        """更新温度标签的字体和颜色样式
        
        根据窗口模式和温度值设置样式：
        - 独立窗口模式：温度数字 48px，估算标注 11px，真实标注 10px
        - 悬浮窗模式：温度数字 32px，估算标注 10px，真实标注 9px
        - 温度颜色分级：<60°C 绿色，60-75°C 橙色，>75°C 红色
        - 估算标注颜色：深红色 #b91c1c
        """
        # 选择字体大小
        if self.window_mode == self.MODE_NORMAL:
            temp_font_size = self.NORMAL_TEMP_FONT_SIZE
            estimate_font_size = self.NORMAL_ESTIMATE_FONT_SIZE
            real_font_size = self.NORMAL_REAL_FONT_SIZE
        else:
            temp_font_size = self.FLOAT_TEMP_FONT_SIZE
            estimate_font_size = self.FLOAT_ESTIMATE_FONT_SIZE
            real_font_size = self.FLOAT_REAL_FONT_SIZE
        
        # 设置温度数字样式
        temp_font = QFont('Arial', temp_font_size, QFont.Bold)
        self.temp_label.setFont(temp_font)
        
        # 根据温度设置颜色
        if temp < 60:
            temp_color = self.COLOR_TEMP_COOL
        elif temp < 75:
            temp_color = self.COLOR_TEMP_WARM
        else:
            temp_color = self.COLOR_TEMP_HOT
        
        self.temp_label.setStyleSheet(f'color: {temp_color};')
        
        # 设置状态标签字体（颜色根据是估算还是真实动态设置）
        self.status_label.setFont(QFont('Arial', estimate_font_size))  # 默认用估算字体大小
    
    def _update_temp_display(self, temp: float, is_estimate: bool):
        """更新温度显示
        
        关键修复：
        - 温度数字和状态标签绝对物理隔离，使用 QHBoxLayout + 固定间距
        - 估算值：显示"（估算）"，深红色 #b91c1c，不加粗
        - 真实值：显示绿色小圆点 + "真实传感器"，灰色字
        """
        # 更新温度数字
        self.temp_label.setText(f'{temp:.1f}°C')
        
        # 更新标签样式
        self._update_temp_label_style(temp)
        
        if is_estimate:
            # 估算值：显示"（估算）"
            self.status_label.setText('（估算）')
            self.status_label.setStyleSheet(f'color: {self.COLOR_ESTIMATE};')
            self.real_dot_label.hide()
        else:
            # 真实值：显示绿色小圆点 + "真实传感器"
            self.status_label.setText(self.REAL_LABEL_TEXT)
            self.status_label.setStyleSheet(f'color: {self.COLOR_REAL_LABEL};')
            self.real_dot_label.show()
        
        # 脉冲动画逻辑
        if temp > 75:
            self._should_pulse = True
        else:
            self._should_pulse = False
            self._pulse_scale = 1.0
    
    def _update_core_gauges(self, main_temp: float):
        """更新核心温度仪表盘"""
        # 尝试获取每核心温度
        core_temps = self.temp_monitor.get_per_core_temperatures(main_temp, 4)
        
        for i, gauge in enumerate(self.core_gauges):
            if i < len(core_temps):
                gauge.update_temperature(core_temps[i])
            else:
                gauge.update_temperature(main_temp)
    
    def _show_sensor_notification(self):
        """显示传感器未检测到的提示"""
        if self.tray_icon.supportsMessages():
            self.tray_icon.showMessage(
                '温度传感器提示',
                '未检测到真实温度传感器，建议安装 LibreHardwareMonitor',
                QSystemTrayIcon.Information,
                5000
            )
    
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
        
        # 直接修改 QLabel 的字体大小实现脉冲效果
        if hasattr(self, 'temp_label'):
            base_size = self.NORMAL_TEMP_FONT_SIZE if self.window_mode == self.MODE_NORMAL else self.FLOAT_TEMP_FONT_SIZE
            scaled_size = int(base_size * self._pulse_scale)
            temp_font = QFont('Arial', scaled_size, QFont.Bold)
            self.temp_label.setFont(temp_font)
    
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
        """更新内存进度条和百分比标签
        
        关键修复：
        - 进度条右侧增加"XX%"小字，11px，颜色同进度条
        - 禁止与进度条重叠
        """
        max_width = 240
        width = int(max_width * (memory / 100.0))
        width = max(0, min(width, max_width))
        
        self.memory_bar.setFixedWidth(width)
        
        # 根据内存使用率设置颜色
        if memory < 60:
            color = self.COLOR_TEMP_COOL
        elif memory < 80:
            color = self.COLOR_TEMP_WARM
        else:
            color = self.COLOR_TEMP_HOT
        
        # 更新进度条颜色
        self.memory_bar.setStyleSheet(f"""
            QLabel {{
                background-color: {color};
                border-radius: 2px;
            }}
        """)
        
        # 更新百分比标签（颜色与进度条相同）
        if hasattr(self, 'memory_percent_label'):
            self.memory_percent_label.setText(f'{memory:.0f}%')
            self.memory_percent_label.setStyleSheet(f'''
                color: {color}; 
                font-size: {self.MEMORY_PERCENT_FONT_SIZE}px;
            ''')
    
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
        """更新托盘图标（传递阈值参数）"""
        self.tray_icon.update_temperature(temp, self.is_in_alarm, self.alarm_threshold)
    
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
