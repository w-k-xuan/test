# -*- coding: utf-8 -*-
"""
挣值分析工具 - 智能增强完整版（修复版）
功能：数据可视化、历史记录、趋势预测、多项目对比、报表导出
需要安装: pip install matplotlib numpy pandas openpyxl

修复内容：
1. 修复 ax4 未定义导致的崩溃问题
2. 修复 init_sample_data 中缺失 ac 键的问题
3. 添加 save_config 的调用
4. 优化 import 顺序
5. 拆分过长的 __init__ 方法
6. 添加类常量
7. 修复除零风险
8. 统一使用 f-string
"""

import json
import os
from datetime import datetime
from typing import Dict, List, Tuple, Optional, Any

import matplotlib.pyplot as plt
import numpy as np
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False


class AdvancedEVM:
    """挣值分析工具主类"""

    # 窗口常量
    WINDOW_WIDTH = 1400
    WINDOW_HEIGHT = 900
    CHART_FIGSIZE_SMALL = (8, 4)
    CHART_FIGSIZE_LARGE = (12, 8)
    CHART_FIGSIZE_FORECAST = (12, 4)

    # 绩效评分权重
    SCORE_CPI_EXCELLENT = 30
    SCORE_CPI_GOOD = 20
    SCORE_CPI_NORMAL = 10
    SCORE_CPI_POOR = 0
    SCORE_CPI_CRITICAL = -10

    SCORE_SPI_EXCELLENT = 30
    SCORE_SPI_GOOD = 20
    SCORE_SPI_NORMAL = 10
    SCORE_SPI_POOR = 0
    SCORE_SPI_CRITICAL = -10

    SCORE_CV_POSITIVE = 20
    SCORE_CV_NEGATIVE = -10
    SCORE_SV_POSITIVE = 20
    SCORE_SV_NEGATIVE = -10

    # 评级阈值
    GRADE_EXCELLENT = 80
    GRADE_GOOD = 60
    GRADE_NORMAL = 40
    GRADE_WARNING = 20

    # 绩效指数阈值
    CPI_SPI_EXCELLENT = 1.1
    CPI_SPI_GOOD = 0.95
    CPI_SPI_NORMAL = 0.85
    CPI_SPI_WARNING = 0.75

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("挣值分析工具 v3.0 - 专业增强版")
        self.root.geometry(f"{self.WINDOW_WIDTH}x{self.WINDOW_HEIGHT}")

        self.setup_colors()
        self.init_data_structures()
        self.create_ui()
        self.load_config()
        self.setup_sample_data()

        # 程序退出时保存配置
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def setup_colors(self) -> None:
        """设置界面颜色"""
        self.colors = {
            'primary': '#2c3e50',
            'success': '#27ae60',
            'danger': '#e74c3c',
            'warning': '#f39c12',
            'info': '#3498db',
            'light': '#ecf0f1',
            'dark': '#34495e'
        }

    def init_data_structures(self) -> None:
        """初始化数据结构"""
        self.history: List[Dict] = []
        self.current_data: Optional[Dict] = None
        self.projects: Dict = {}

        # 图表相关属性
        self.fig1 = None
        self.fig2 = None
        self.fig3 = None
        self.ax1 = None
        self.ax2 = None
        self.ax3 = None
        self.ax4 = None
        self.canvas1 = None
        self.canvas2 = None
        self.canvas3 = None

    def create_ui(self) -> None:
        """创建用户界面"""
        self.create_menu_bar()
        self.create_main_layout()
        self.create_status_bar()

    def create_menu_bar(self) -> None:
        """创建菜单栏"""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="新建项目", command=self.new_project)
        file_menu.add_command(label="保存报告", command=self.save_report)
        file_menu.add_command(label="导出Excel", command=self.export_to_excel)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.on_closing)

        # 工具菜单
        tools_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="工具", menu=tools_menu)
        tools_menu.add_command(label="批量分析", command=self.batch_analysis)
        tools_menu.add_command(label="敏感性分析", command=self.sensitivity_analysis)
        tools_menu.add_command(label="生成对比报告", command=self.generate_comparison)

        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="使用说明", command=self.show_help)
        help_menu.add_command(label="关于", command=self.show_about)

    def create_main_layout(self) -> None:
        """创建主布局"""
        main_paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 左侧输入面板
        left_frame = ttk.Frame(main_paned)
        main_paned.add(left_frame, weight=1)

        # 右侧结果显示面板
        right_paned = ttk.PanedWindow(main_paned, orient=tk.VERTICAL)
        main_paned.add(right_paned, weight=2)

        self.create_input_panel(left_frame)
        self.create_control_panel(left_frame)
        self.create_report_panel(right_paned)
        self.create_chart_panel(right_paned)

    def create_input_panel(self, parent: ttk.Frame) -> None:
        """创建输入面板"""
        input_frame = ttk.LabelFrame(parent, text="项目数据输入", padding=15)
        input_frame.pack(fill=tk.X, pady=(0, 10))

        # 项目基本信息
        basic_frame = ttk.Frame(input_frame)
        basic_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(basic_frame, text="项目名称:", font=("Arial", 10, "bold")).grid(row=0, column=0, sticky=tk.W, padx=5)
        self.project_name = ttk.Entry(basic_frame, width=30)
        self.project_name.grid(row=0, column=1, padx=5)
        self.project_name.insert(0, "新项目")

        ttk.Label(basic_frame, text="报告周期:", font=("Arial", 10, "bold")).grid(row=0, column=2, sticky=tk.W, padx=5)
        self.period_var = tk.StringVar(value="第1期")
        period_combo = ttk.Combobox(basic_frame, textvariable=self.period_var,
                                    values=[f"第{i}期" for i in range(1, 21)], width=10)
        period_combo.grid(row=0, column=3, padx=5)

        # EVM指标输入
        evm_frame = ttk.LabelFrame(input_frame, text="挣值管理指标", padding=10)
        evm_frame.pack(fill=tk.X, pady=(0, 10))

        fields = [
            ("计划价值 (PV):", "pv", "1000", "元"),
            ("实际成本 (AC):", "ac", "1200", "元"),
            ("挣值 (EV):", "ev", "800", "元"),
            ("完工预算 (BAC):", "bac", "5000", "元"),
            ("项目工期:", "duration", "12", "月")
        ]

        self.entries = {}
        for i, (label, key, default, unit) in enumerate(fields):
            ttk.Label(evm_frame, text=label, width=15).grid(row=i, column=0, sticky=tk.W, padx=5, pady=5)
            entry = ttk.Entry(evm_frame, width=20)
            entry.grid(row=i, column=1, padx=5, pady=5)
            entry.insert(0, default)
            ttk.Label(evm_frame, text=unit).grid(row=i, column=2, sticky=tk.W, padx=5)
            self.entries[key] = entry

        # 高级选项
        advanced_frame = ttk.LabelFrame(input_frame, text="高级选项", padding=10)
        advanced_frame.pack(fill=tk.X)

        self.cpi_weight = tk.DoubleVar(value=0.5)
        ttk.Label(advanced_frame, text="成本权重:").grid(row=0, column=0, padx=5)
        ttk.Scale(advanced_frame, from_=0, to=1, variable=self.cpi_weight,
                  orient=tk.HORIZONTAL, length=150).grid(row=0, column=1, padx=5)
        ttk.Label(advanced_frame, textvariable=self.cpi_weight).grid(row=0, column=2, padx=5)

        self.risk_factor = tk.DoubleVar(value=1.0)
        ttk.Label(advanced_frame, text="风险系数:").grid(row=1, column=0, padx=5)
        ttk.Scale(advanced_frame, from_=0.8, to=1.5, variable=self.risk_factor,
                  orient=tk.HORIZONTAL, length=150).grid(row=1, column=1, padx=5)
        ttk.Label(advanced_frame, textvariable=self.risk_factor).grid(row=1, column=2, padx=5)

    def create_control_panel(self, parent: ttk.Frame) -> None:
        """创建控制面板"""
        control_frame = ttk.LabelFrame(parent, text="操作控制", padding=10)
        control_frame.pack(fill=tk.X)

        # 第一行按钮
        btn_frame1 = ttk.Frame(control_frame)
        btn_frame1.pack(fill=tk.X, pady=5)

        ttk.Button(btn_frame1, text="计算分析", command=self.calculate, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame1, text="保存记录", command=self.save_record, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame1, text="清空结果", command=self.clear_results, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame1, text="重置输入", command=self.reset_inputs, width=12).pack(side=tk.LEFT, padx=5)

        # 第二行按钮
        btn_frame2 = ttk.Frame(control_frame)
        btn_frame2.pack(fill=tk.X, pady=5)

        ttk.Button(btn_frame2, text="示例场景", command=self.load_scenario, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame2, text="历史记录", command=self.show_history_dialog, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame2, text="趋势预测", command=self.show_forecast, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame2, text="生成图表", command=self.generate_charts, width=12).pack(side=tk.LEFT, padx=5)

        # 进度条
        self.progress = ttk.Progressbar(control_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(10, 0))

    def create_report_panel(self, parent: ttk.PanedWindow) -> None:
        """创建报告面板"""
        report_frame = ttk.LabelFrame(parent, text="分析报告", padding=10)
        parent.add(report_frame, weight=1)

        text_frame = ttk.Frame(report_frame)
        text_frame.pack(fill=tk.BOTH, expand=True)

        self.report_text = tk.Text(text_frame, wrap=tk.WORD, font=("Consolas", 10),
                                   bg="#f8f8f8", fg="#000000")
        scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=self.report_text.yview)
        self.report_text.configure(yscrollcommand=scrollbar.set)

        self.report_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 配置文本标签
        self.report_text.tag_configure("title", font=("Arial", 14, "bold"),
                                       foreground=self.colors['primary'])
        self.report_text.tag_configure("header", font=("Arial", 11, "bold"),
                                       foreground=self.colors['dark'])
        self.report_text.tag_configure("positive", foreground=self.colors['success'])
        self.report_text.tag_configure("negative", foreground=self.colors['danger'])
        self.report_text.tag_configure("warning", foreground=self.colors['warning'])

    def create_chart_panel(self, parent: ttk.PanedWindow) -> None:
        """创建图表面板"""
        chart_frame = ttk.LabelFrame(parent, text="可视化分析", padding=10)
        parent.add(chart_frame, weight=1)

        self.chart_notebook = ttk.Notebook(chart_frame)
        self.chart_notebook.pack(fill=tk.BOTH, expand=True)

        self.create_performance_chart()
        self.create_trend_chart()
        self.create_forecast_chart()

    def create_performance_chart(self) -> None:
        """创建绩效图表"""
        frame = ttk.Frame(self.chart_notebook)
        self.chart_notebook.add(frame, text="绩效分析")

        self.fig1, (self.ax1, self.ax2) = plt.subplots(1, 2, figsize=self.CHART_FIGSIZE_SMALL)
        self.fig1.tight_layout(pad=3.0)

        self.canvas1 = FigureCanvasTkAgg(self.fig1, master=frame)
        self.canvas1.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_trend_chart(self) -> None:
        """创建趋势图表"""
        frame = ttk.Frame(self.chart_notebook)
        self.chart_notebook.add(frame, text="趋势分析")

        self.fig2, self.ax3 = plt.subplots(figsize=self.CHART_FIGSIZE_SMALL)
        self.canvas2 = FigureCanvasTkAgg(self.fig2, master=frame)
        self.canvas2.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_forecast_chart(self) -> None:
        """创建预测图表"""
        frame = ttk.Frame(self.chart_notebook)
        self.chart_notebook.add(frame, text="预测分析")

        self.fig3, self.ax4 = plt.subplots(figsize=self.CHART_FIGSIZE_SMALL)
        self.canvas3 = FigureCanvasTkAgg(self.fig3, master=frame)
        self.canvas3.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_status_bar(self) -> None:
        """创建状态栏"""
        self.status_bar = ttk.Label(self.root, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def calculate_metrics(self, pv: float, ac: float, ev: float, bac: float,
                          duration: int = 12) -> Dict[str, Any]:
        """
        计算完整的挣值指标

        Args:
            pv: 计划价值
            ac: 实际成本
            ev: 挣值
            bac: 完工预算
            duration: 项目工期（月）

        Returns:
            包含所有挣值指标的字典
        """
        # 安全除法辅助函数
        def safe_div(a: float, b: float, default: float = 0.0) -> float:
            return a / b if abs(b) > 1e-9 else default

        # 基础指标
        cv = ev - ac
        sv = ev - pv
        cpi = safe_div(ev, ac)
        spi = safe_div(ev, pv)

        # 预测指标 - 使用标准EAC公式
        eac = safe_div(bac, cpi) if cpi > 0 else bac
        # 乐观估算：使用1.1倍效率
        eac_optimistic = ac + safe_div(bac - ev, cpi * 1.1) if cpi > 0 else bac
        # 悲观估算：使用0.9倍效率
        eac_pessimistic = ac + safe_div(bac - ev, cpi * 0.9) if cpi > 0 else bac

        etc = eac - ac
        vac = bac - eac

        # TCPI
        tcpi = safe_div(bac - ev, bac - ac)

        # 完成百分比
        percent_complete = safe_div(ev, bac) * 100
        percent_spent = safe_div(ac, bac) * 100

        # 绩效评估
        performance_index = (cpi * self.cpi_weight.get() + spi * (1 - self.cpi_weight.get()))
        risk_adjusted_eac = eac * self.risk_factor.get()

        return {
            'cv': cv, 'sv': sv, 'cpi': cpi, 'spi': spi,
            'eac': eac, 'eac_opt': eac_optimistic, 'eac_pess': eac_pessimistic,
            'etc': etc, 'vac': vac, 'tcpi': tcpi,
            'percent_complete': percent_complete,
            'percent_spent': percent_spent,
            'performance_index': performance_index,
            'risk_adjusted_eac': risk_adjusted_eac
        }

    def get_status_grade(self, metrics: Dict[str, Any]) -> Tuple[str, str]:
        """
        获取项目状态评级

        Args:
            metrics: 挣值指标字典

        Returns:
            (评级名称, 颜色代码)
        """
        score = 0

        # 成本绩效评分
        if metrics['cpi'] >= self.CPI_SPI_EXCELLENT:
            score += self.SCORE_CPI_EXCELLENT
        elif metrics['cpi'] >= self.CPI_SPI_GOOD:
            score += self.SCORE_CPI_GOOD
        elif metrics['cpi'] >= self.CPI_SPI_NORMAL:
            score += self.SCORE_CPI_NORMAL
        elif metrics['cpi'] >= self.CPI_SPI_WARNING:
            score += self.SCORE_CPI_POOR
        else:
            score += self.SCORE_CPI_CRITICAL

        # 进度绩效评分
        if metrics['spi'] >= self.CPI_SPI_EXCELLENT:
            score += self.SCORE_SPI_EXCELLENT
        elif metrics['spi'] >= self.CPI_SPI_GOOD:
            score += self.SCORE_SPI_GOOD
        elif metrics['spi'] >= self.CPI_SPI_NORMAL:
            score += self.SCORE_SPI_NORMAL
        elif metrics['spi'] >= self.CPI_SPI_WARNING:
            score += self.SCORE_SPI_POOR
        else:
            score += self.SCORE_SPI_CRITICAL

        # 偏差评分
        if metrics['cv'] > 0:
            score += self.SCORE_CV_POSITIVE
        elif metrics['cv'] < 0:
            score += self.SCORE_CV_NEGATIVE

        if metrics['sv'] > 0:
            score += self.SCORE_SV_POSITIVE
        elif metrics['sv'] < 0:
            score += self.SCORE_SV_NEGATIVE

        # 评级
        if score >= self.GRADE_EXCELLENT:
            return "优秀", self.colors['success']
        elif score >= self.GRADE_GOOD:
            return "良好", self.colors['info']
        elif score >= self.GRADE_NORMAL:
            return "正常", self.colors['primary']
        elif score >= self.GRADE_WARNING:
            return "关注", self.colors['warning']
        else:
            return "危急", self.colors['danger']

    def generate_report(self, pv: float, ac: float, ev: float, bac: float,
                        metrics: Dict[str, Any]) -> List[Tuple[str, Optional[str]]]:
        """
        生成详细报告

        Args:
            pv: 计划价值
            ac: 实际成本
            ev: 挣值
            bac: 完工预算
            metrics: 挣值指标字典

        Returns:
            报告内容列表，每个元素为(文本, 标签)
        """
        report = []
        report.append(("挣值管理分析报告\n", "title"))
        report.append(("=" * 80 + "\n\n", None))

        # 项目信息
        report.append(("【项目基本信息】\n", "header"))
        report.append((f"  项目名称: {self.project_name.get()}\n", None))
        report.append((f"  报告周期: {self.period_var.get()}\n", None))
        report.append((f"  分析时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n", None))

        # 输入数据
        report.append(("【输入数据】\n", "header"))
        report.append((f"  计划价值 (PV): {pv:>12,.2f} 元\n", None))
        report.append((f"  实际成本 (AC): {ac:>12,.2f} 元\n", None))
        report.append((f"  挣值 (EV): {ev:>12,.2f} 元\n", None))
        report.append((f"  完工预算 (BAC): {bac:>12,.2f} 元\n\n", None))

        # 核心指标
        report.append(("【核心挣值指标】\n", "header"))

        cv_color = "positive" if metrics['cv'] >= 0 else "negative"
        report.append((f"  成本偏差 (CV): {metrics['cv']:>+12,.2f} 元\n", cv_color))
        sv_color = "positive" if metrics['sv'] >= 0 else "negative"
        report.append((f"  进度偏差 (SV): {metrics['sv']:>+12,.2f} 元\n", sv_color))
        report.append((f"  成本绩效指数 (CPI): {metrics['cpi']:>12.3f}\n", None))
        report.append((f"  进度绩效指数 (SPI): {metrics['spi']:>12.3f}\n\n", None))

        # 预测指标
        report.append(("【预测分析】\n", "header"))
        report.append((f"  完工估算 (EAC): {metrics['eac']:>12,.2f} 元\n", None))
        report.append((f"  完工尚需估算 (ETC): {metrics['etc']:>12,.2f} 元\n", None))
        report.append((f"  完工偏差 (VAC): {metrics['vac']:>+12,.2f} 元\n", None))
        report.append((f"  完工绩效指数 (TCPI): {metrics['tcpi']:>12.3f}\n\n", None))

        # 状态评估
        grade, grade_color = self.get_status_grade(metrics)
        report.append(("【项目状态评估】\n", "header"))
        report.append(("  综合评级: ", None))
        report.append((f"{grade}\n", grade_color))
        report.append((f"  实际完成进度: {metrics['percent_complete']:>11.1f}%\n", None))
        report.append((f"  实际成本消耗: {metrics['percent_spent']:>11.1f}%\n\n", None))

        # 管理建议
        report.append(("【管理建议】\n", "header"))
        suggestions = self.generate_suggestions(metrics)
        for suggestion in suggestions:
            report.append((f"  • {suggestion}\n", None))

        report.append(("\n" + "=" * 80 + "\n", None))

        return report

    def generate_suggestions(self, metrics: Dict[str, Any]) -> List[str]:
        """
        生成管理建议

        Args:
            metrics: 挣值指标字典

        Returns:
            建议列表
        """
        suggestions = []

        # 成本相关建议
        if metrics['cpi'] < self.CPI_SPI_NORMAL:
            suggestions.append(
                f"成本控制：CPI={metrics['cpi']:.3f}低于警戒线，"
                "建议立即审查资源使用效率，控制成本支出"
            )
        elif metrics['cpi'] < self.CPI_SPI_GOOD:
            suggestions.append(
                f"成本关注：CPI={metrics['cpi']:.3f}略低于标准，需关注成本趋势"
            )
        elif metrics['cpi'] > self.CPI_SPI_EXCELLENT:
            suggestions.append(
                f"成本节约：CPI={metrics['cpi']:.3f}表现优秀，可考虑资源再分配"
            )

        # 进度相关建议
        if metrics['spi'] < self.CPI_SPI_NORMAL:
            suggestions.append(
                f"进度滞后：SPI={metrics['spi']:.3f}低于警戒线，"
                "建议加快进度，考虑加班或增加资源"
            )
        elif metrics['spi'] < self.CPI_SPI_GOOD:
            suggestions.append(
                f"进度延迟：SPI={metrics['spi']:.3f}略低于标准，需加强进度管理"
            )
        elif metrics['spi'] > self.CPI_SPI_EXCELLENT:
            suggestions.append(
                f"进度超前：SPI={metrics['spi']:.3f}表现优秀，可重新评估资源需求"
            )

        # 组合问题
        if metrics['cpi'] < 0.9 and metrics['spi'] < 0.9:
            suggestions.append(
                "双重危机：成本和进度均出现问题，"
                "建议召开项目紧急会议，重新评估项目计划"
            )
        elif metrics['cpi'] > self.CPI_SPI_EXCELLENT and metrics['spi'] < self.CPI_SPI_NORMAL:
            suggestions.append(
                "效率失衡：成本节约但进度滞后，建议增加关键路径资源投入"
            )
        elif metrics['cpi'] < self.CPI_SPI_NORMAL and metrics['spi'] > self.CPI_SPI_EXCELLENT:
            suggestions.append(
                "效率失衡：成本超支但进度超前，建议审查工作质量和资源使用"
            )

        # 预测建议
        eac_ratio = metrics['eac'] / (self.current_data['bac'] if self.current_data else 1)
        if eac_ratio > 1.2:
            suggestions.append(
                f"预算预警：预计超支{(eac_ratio - 1) * 100:.0f}%，"
                "建议调整预算或重新谈判"
            )
        elif eac_ratio < 0.9:
            suggestions.append(
                f"预算节约：预计节约{(1 - eac_ratio) * 100:.0f}%，"
                "可考虑增加项目范围或提前完成"
            )

        if not suggestions:
            suggestions.append("项目运行良好，继续保持当前管理方式")
            suggestions.append("建议建立持续监控机制，定期进行挣值分析")

        return suggestions

    def update_charts(self, pv: float, ac: float, ev: float,
                      metrics: Dict[str, Any]) -> None:
        """更新所有图表"""
        if self.ax1 is None or self.ax2 is None:
            return

        # 绩效图表
        self.ax1.clear()
        self.ax2.clear()

        # 偏差图
        categories = ['CV', 'SV']
        values = [metrics['cv'], metrics['sv']]
        colors = [self.colors['success'] if v >= 0 else self.colors['danger'] for v in values]
        bars = self.ax1.bar(categories, values, color=colors, alpha=0.7)
        self.ax1.axhline(y=0, color='black', linestyle='-', linewidth=0.5)
        self.ax1.set_title('成本与进度偏差', fontsize=12, fontweight='bold')
        self.ax1.set_ylabel('偏差值 (元)')
        for bar, val in zip(bars, values):
            height = bar.get_height()
            self.ax1.text(bar.get_x() + bar.get_width() / 2., height,
                          f'{val:+.0f}', ha='center',
                          va='bottom' if val > 0 else 'top')

        # 绩效指数图
        indices = ['CPI', 'SPI']
        values2 = [metrics['cpi'], metrics['spi']]
        self.ax2.bar(indices, values2, color=['#3498db', '#e74c3c'], alpha=0.7)
        self.ax2.axhline(y=1, color=self.colors['success'], linestyle='--',
                         linewidth=2, label='基准线 (1.0)')
        self.ax2.set_title('绩效指数', fontsize=12, fontweight='bold')
        self.ax2.set_ylabel('指数值')
        self.ax2.set_ylim(0, max(1.5, max(values2) + 0.2))
        self.ax2.legend()
        for i, val in enumerate(values2):
            self.ax2.text(i, val + 0.02, f'{val:.3f}', ha='center')

        self.fig1.tight_layout()
        self.canvas1.draw()

        # 趋势图
        if self.history and len(self.history) > 0 and self.ax3 is not None:
            self.ax3.clear()
            periods = list(range(1, len(self.history) + 1))
            cpi_history = [h['metrics']['cpi'] for h in self.history]
            spi_history = [h['metrics']['spi'] for h in self.history]

            self.ax3.plot(periods, cpi_history, 'b-o', label='CPI趋势',
                          linewidth=2, markersize=8)
            self.ax3.plot(periods, spi_history, 'r-s', label='SPI趋势',
                          linewidth=2, markersize=8)
            self.ax3.axhline(y=1, color='green', linestyle='--', alpha=0.7)
            self.ax3.set_xlabel('报告周期')
            self.ax3.set_ylabel('绩效指数')
            self.ax3.set_title('绩效指数历史趋势', fontsize=12, fontweight='bold')
            self.ax3.legend()
            self.ax3.grid(True, alpha=0.3)
            self.fig2.tight_layout()
            self.canvas2.draw()

    def calculate(self) -> None:
        """主计算函数"""
        try:
            self.progress.start()
            self.status_bar.config(text="正在计算...")
            self.root.update()

            # 获取输入并验证
            pv = float(self.entries['pv'].get())
            ac = float(self.entries['ac'].get())
            ev = float(self.entries['ev'].get())
            bac = float(self.entries['bac'].get())
            duration = int(self.entries['duration'].get())

            # 验证输入
            if pv < 0 or ac < 0 or ev < 0 or bac < 0:
                messagebox.showerror("错误", "所有值必须为非负数")
                return

            # 计算指标
            metrics = self.calculate_metrics(pv, ac, ev, bac, duration)

            # 生成报告
            report = self.generate_report(pv, ac, ev, bac, metrics)

            # 显示报告
            self.report_text.delete(1.0, tk.END)
            for text, tag in report:
                if tag:
                    self.report_text.insert(tk.END, text, tag)
                else:
                    self.report_text.insert(tk.END, text)

            # 更新图表
            self.update_charts(pv, ac, ev, metrics)

            # 保存当前数据
            self.current_data = {
                'pv': pv, 'ac': ac, 'ev': ev, 'bac': bac,
                'duration': duration,
                'metrics': metrics,
                'project_name': self.project_name.get(),
                'period': self.period_var.get(),
                'timestamp': datetime.now()
            }

            self.status_bar.config(text="计算完成")

        except ValueError:
            messagebox.showerror("错误", "请输入有效的数字")
            self.status_bar.config(text="输入错误")
        finally:
            self.progress.stop()

    def save_record(self) -> None:
        """保存记录到历史"""
        if self.current_data:
            self.history.append(self.current_data.copy())
            messagebox.showinfo("成功", f"已保存到历史记录\n当前共{len(self.history)}条记录")
            self.status_bar.config(text="已保存记录")
        else:
            messagebox.showwarning("警告", "请先计算一次")

    def show_history_dialog(self) -> None:
        """显示历史记录对话框"""
        if not self.history:
            messagebox.showinfo("提示", "暂无历史记录")
            return

        history_window = tk.Toplevel(self.root)
        history_window.title("历史记录")
        history_window.geometry("800x500")

        columns = ('周期', '项目', 'PV', 'AC', 'EV', 'CPI', 'SPI', 'EAC', '评级')
        tree = ttk.Treeview(history_window, columns=columns, show='headings')

        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=100)

        for record in self.history:
            grade, _ = self.get_status_grade(record['metrics'])
            tree.insert('', 'end', values=(
                record['period'], record['project_name'],
                record['pv'], record['ac'], record['ev'],
                f"{record['metrics']['cpi']:.3f}",
                f"{record['metrics']['spi']:.3f}",
                f"{record['metrics']['eac']:.0f}",
                grade
            ))

        scrollbar = ttk.Scrollbar(history_window, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(history_window)
        btn_frame.pack(fill=tk.X, pady=10)

        def clear_history():
            if messagebox.askyesno("确认", "确定要清空所有历史记录吗？"):
                self.history.clear()
                history_window.destroy()
                messagebox.showinfo("成功", "历史记录已清空")

        ttk.Button(btn_frame, text="清空历史", command=clear_history).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="关闭", command=history_window.destroy).pack(side=tk.RIGHT, padx=10)

    def show_forecast(self) -> None:
        """显示趋势预测"""
        if not self.current_data:
            messagebox.showwarning("警告", "请先计算一次")
            return

        forecast_window = tk.Toplevel(self.root)
        forecast_window.title("趋势预测")
        forecast_window.geometry("900x600")

        fig, (ax1, ax2, ax3) = plt.subplots(1, 3, figsize=self.CHART_FIGSIZE_FORECAST)

        metrics = self.current_data['metrics']

        # CPI/SPI预测
        months = list(range(1, 13))
        current_cpi = metrics['cpi']
        current_spi = metrics['spi']

        cpi_forecast = [current_cpi * (0.98 ** i) for i in range(12)]
        spi_forecast = [current_spi * (0.99 ** i) for i in range(12)]

        ax1.plot(months, cpi_forecast, 'b-o', label='CPI预测', linewidth=2)
        ax1.plot(months, spi_forecast, 'r-s', label='SPI预测', linewidth=2)
        ax1.axhline(y=1, color='green', linestyle='--', label='基准线')
        ax1.set_xlabel('月份')
        ax1.set_ylabel('绩效指数')
        ax1.set_title('绩效指数趋势预测')
        ax1.legend()
        ax1.grid(True, alpha=0.3)

        # EAC区间预测
        bac = self.current_data['bac']
        eac_values = [metrics['eac']]
        eac_upper = [metrics['eac_pess'] if metrics['eac_pess'] > 0 else metrics['eac']]
        eac_lower = [metrics['eac_opt'] if metrics['eac_opt'] > 0 else metrics['eac']]

        for i in range(1, 7):
            eac_values.append(eac_values[-1] * 1.03)
            eac_upper.append(eac_upper[-1] * 1.05)
            eac_lower.append(eac_lower[-1] * 1.01)

        x_range = range(7)
        ax2.fill_between(x_range, eac_lower, eac_upper, alpha=0.3, color='gray', label='预测区间')
        ax2.plot(x_range, eac_values, 'g-o', linewidth=2, label='最可能值')
        ax2.axhline(y=bac, color='red', linestyle='--', label='原始预算')
        ax2.set_xlabel('预测周期 (季度)')
        ax2.set_ylabel('完工估算 (EAC)')
        ax2.set_title('完工成本预测')
        ax2.legend()
        ax2.grid(True, alpha=0.3)

        # 完成时间预测
        current_progress = metrics['percent_complete']
        planned_progress = [i * (100 / 12) for i in range(1, 13)]
        actual_progress = [min(current_progress * (i / 5), 100) for i in range(1, 13)]

        ax3.plot(range(1, 13), planned_progress, 'b--', label='计划进度', linewidth=2)
        ax3.plot(range(1, 13), actual_progress, 'r-', label='实际进度', linewidth=2)
        ax3.set_xlabel('月份')
        ax3.set_ylabel('完成进度 (%)')
        ax3.set_title('进度预测')
        ax3.legend()
        ax3.grid(True, alpha=0.3)

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=forecast_window)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        canvas.draw()

    def generate_charts(self) -> None:
        """生成详细图表"""
        if not self.current_data:
            messagebox.showwarning("警告", "请先计算一次")
            return

        chart_window = tk.Toplevel(self.root)
        chart_window.title("详细图表分析")
        chart_window.geometry("1200x800")

        fig = plt.figure(figsize=self.CHART_FIGSIZE_LARGE)

        # 雷达图
        ax1 = fig.add_subplot(221, projection='polar')
        metrics = self.current_data['metrics']
        bac = self.current_data['bac']

        categories = ['成本效率', '进度效率', '成本偏差', '进度偏差', '预测准确性', '整体绩效']
        values = [
            min(metrics['cpi'], 2) / 2,
            min(metrics['spi'], 2) / 2,
            max(0, min(1, (metrics['cv'] / bac + 1))) if bac > 0 else 0.5,
            max(0, min(1, (metrics['sv'] / bac + 1))) if bac > 0 else 0.5,
            max(0, min(1, 1 - abs(metrics['eac'] / bac - 1))),
            metrics['performance_index']
        ]
        values = [max(0, min(1, v)) for v in values]

        angles = np.linspace(0, 2 * np.pi, len(categories), endpoint=False).tolist()
        values += values[:1]
        angles += angles[:1]

        ax1.plot(angles, values, 'o-', linewidth=2)
        ax1.fill(angles, values, alpha=0.25)
        ax1.set_xticks(angles[:-1])
        ax1.set_xticklabels(categories)
        ax1.set_title('项目绩效雷达图', fontsize=14, fontweight='bold')

        # 偏差图
        ax2 = fig.add_subplot(222)
        cv_color = self.colors['success'] if metrics['cv'] >= 0 else self.colors['danger']
        sv_color = self.colors['success'] if metrics['sv'] >= 0 else self.colors['danger']
        ax2.bar(['成本偏差(CV)', '进度偏差(SV)'], [metrics['cv'], metrics['sv']],
                color=[cv_color, sv_color])
        ax2.axhline(y=0, color='black', linestyle='-', linewidth=1)
        ax2.set_title('偏差分析')
        ax2.set_ylabel('偏差值 (元)')

        # 预算对比
        ax3 = fig.add_subplot(223)
        eac_data = [bac, metrics['eac']]
        ax3.bar(['原始预算', '完工估算'], eac_data, color=['green', 'orange'])
        ax3.set_title('预算 vs 估算')
        ax3.set_ylabel('金额 (元)')

        # 完成情况
        ax4 = fig.add_subplot(224)
        progress_data = [metrics['percent_complete'], metrics['percent_spent']]
        ax4.bar(['完成进度', '成本消耗'], progress_data, color=['blue', 'red'])
        ax4.axhline(y=100, color='green', linestyle='--', label='100%')
        ax4.set_title('完成情况对比')
        ax4.set_ylabel('百分比 (%)')
        ax4.legend()

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=chart_window)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        canvas.draw()

    def export_to_excel(self) -> None:
        """导出到Excel"""
        if not self.current_data and not self.history:
            messagebox.showwarning("警告", "没有可导出的数据")
            return

        if not PANDAS_AVAILABLE:
            messagebox.showerror("错误", "请先安装pandas: pip install pandas openpyxl")
            return

        try:
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )

            if file_path:
                data = []
                for record in self.history:
                    data.append({
                        '项目名称': record['project_name'],
                        '报告周期': record['period'],
                        '计划价值(PV)': record['pv'],
                        '实际成本(AC)': record['ac'],
                        '挣值(EV)': record['ev'],
                        '完工预算(BAC)': record['bac'],
                        '成本偏差(CV)': record['metrics']['cv'],
                        '进度偏差(SV)': record['metrics']['sv'],
                        '成本绩效指数(CPI)': record['metrics']['cpi'],
                        '进度绩效指数(SPI)': record['metrics']['spi'],
                        '完工估算(EAC)': record['metrics']['eac'],
                        '完成进度(%)': record['metrics']['percent_complete'],
                        '成本消耗(%)': record['metrics']['percent_spent']
                    })

                df = pd.DataFrame(data)
                df.to_excel(file_path, index=False, sheet_name='挣值分析历史')
                messagebox.showinfo("成功", f"数据已导出到: {file_path}")

        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def save_report(self) -> None:
        """保存报告为文本文件"""
        if not self.current_data:
            messagebox.showwarning("警告", "请先计算一次")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )

        if file_path:
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(self.report_text.get(1.0, tk.END))
            messagebox.showinfo("成功", f"报告已保存到: {file_path}")

    def load_scenario(self) -> None:
        """加载示例场景"""
        scenario_window = tk.Toplevel(self.root)
        scenario_window.title("选择示例场景")
        scenario_window.geometry("400x300")

        scenarios = {
            "健康项目": (2000, 1900, 2100, 10000, 12),
            "问题项目": (2000, 2800, 1600, 10000, 12),
            "典型项目": (3500, 3800, 3200, 10000, 12),
            "优秀项目": (1500, 1400, 1600, 8000, 10),
            "紧急项目": (3000, 4000, 2500, 12000, 8)
        }

        ttk.Label(scenario_window, text="请选择示例场景:", font=("Arial", 12)).pack(pady=20)

        for name, values in scenarios.items():
            btn = ttk.Button(scenario_window, text=name, width=20,
                             command=lambda v=values, n=name: self.apply_scenario(v, n, scenario_window))
            btn.pack(pady=5)

    def apply_scenario(self, values: Tuple, name: str, window: tk.Toplevel) -> None:
        """应用选中的场景"""
        self.entries['pv'].delete(0, tk.END)
        self.entries['pv'].insert(0, str(values[0]))
        self.entries['ac'].delete(0, tk.END)
        self.entries['ac'].insert(0, str(values[1]))
        self.entries['ev'].delete(0, tk.END)
        self.entries['ev'].insert(0, str(values[2]))
        self.entries['bac'].delete(0, tk.END)
        self.entries['bac'].insert(0, str(values[3]))
        self.entries['duration'].delete(0, tk.END)
        self.entries['duration'].insert(0, str(values[4]))
        self.project_name.delete(0, tk.END)
        self.project_name.insert(0, name)

        window.destroy()
        self.status_bar.config(text=f"已加载场景: {name}")

    def batch_analysis(self) -> None:
        """批量分析"""
        batch_window = tk.Toplevel(self.root)
        batch_window.title("批量分析")
        batch_window.geometry("600x400")

        text_area = scrolledtext.ScrolledText(batch_window, font=("Courier", 10))
        text_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        test_cases = [
            ("场景1: 理想情况", 1000, 900, 1100, 5000),
            ("场景2: 典型问题", 1000, 1300, 800, 5000),
            ("场景3: 成本超支", 1000, 1500, 900, 5000),
            ("场景4: 进度滞后", 1000, 1000, 800, 5000),
            ("场景5: 双重危机", 1000, 1500, 700, 5000)
        ]

        results = ["=" * 80 + "\n", "挣值分析批量测试结果\n", "=" * 80 + "\n\n"]

        for name, pv, ac, ev, bac in test_cases:
            metrics = self.calculate_metrics(pv, ac, ev, bac, 12)
            grade, _ = self.get_status_grade(metrics)
            results.append(f"{name}\n")
            results.append(f"  PV={pv:.0f}, AC={ac:.0f}, EV={ev:.0f}, BAC={bac:.0f}\n")
            results.append(f"  CPI={metrics['cpi']:.3f}, SPI={metrics['spi']:.3f}, "
                          f"CV={metrics['cv']:+.0f}, SV={metrics['sv']:+.0f}\n")
            results.append(f"  评级: {grade}, EAC={metrics['eac']:.0f}\n")
            results.append("-" * 60 + "\n")

        text_area.insert(1.0, ''.join(results))

    def sensitivity_analysis(self) -> None:
        """敏感性分析"""
        if not self.current_data:
            messagebox.showwarning("警告", "请先计算一次")
            return

        sensitivity_window = tk.Toplevel(self.root)
        sensitivity_window.title("敏感性分析")
        sensitivity_window.geometry("800x600")

        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4))

        metrics = self.current_data['metrics']
        base_cpi = metrics['cpi']
        bac = self.current_data['bac']

        # CPI敏感性
        variations = np.linspace(0.7, 1.3, 20)
        safe_cpi = max(base_cpi, 0.01)  # 避免除零
        eac_variations = bac / (safe_cpi * variations)

        ax1.plot(variations, eac_variations, 'b-', linewidth=2)
        ax1.axvline(x=1, color='red', linestyle='--', label='当前值')
        ax1.axhline(y=bac, color='green', linestyle='--', alpha=0.7)
        ax1.set_xlabel('CPI变化因子')
        ax1.set_ylabel('EAC (元)')
        ax1.set_title('EAC对CPI的敏感性')
        ax1.legend()
        ax1.grid(True, alpha=0.3)

        # 成本-进度敏感性
        cpi_range = np.linspace(0.7, 1.3, 10)
        spi_range = np.linspace(0.7, 1.3, 10)
        C, S = np.meshgrid(cpi_range, spi_range)
        performance = (C * 0.5 + S * 0.5) * 100

        contour = ax2.contourf(C, S, performance, levels=20, cmap='RdYlGn')
        ax2.set_xlabel('CPI')
        ax2.set_ylabel('SPI')
        ax2.set_title('综合绩效敏感性')
        plt.colorbar(contour, ax=ax2, label='综合绩效')

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=sensitivity_window)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        canvas.draw()

    def generate_comparison(self) -> None:
        """生成对比报告"""
        if len(self.history) < 2:
            messagebox.showwarning("警告", "至少需要2条历史记录才能对比")
            return

        comparison_window = tk.Toplevel(self.root)
        comparison_window.title("项目对比报告")
        comparison_window.geometry("1000x700")

        fig = plt.figure(figsize=self.CHART_FIGSIZE_LARGE)

        # 提取数据
        periods = [h['period'] for h in self.history[-5:]]
        cpi_values = [h['metrics']['cpi'] for h in self.history[-5:]]
        spi_values = [h['metrics']['spi'] for h in self.history[-5:]]

        # CPI/SPI趋势对比
        ax1 = fig.add_subplot(221)
        x = range(len(periods))
        ax1.plot(x, cpi_values, 'b-o', label='CPI', linewidth=2, markersize=8)
        ax1.plot(x, spi_values, 'r-s', label='SPI', linewidth=2, markersize=8)
        ax1.axhline(y=1, color='green', linestyle='--')
        ax1.set_xticks(x)
        ax1.set_xticklabels(periods, rotation=45)
        ax1.set_ylabel('绩效指数')
        ax1.set_title('绩效趋势对比')
        ax1.legend()
        ax1.grid(True, alpha=0.3)

        # 偏差对比
        ax2 = fig.add_subplot(222)
        cv_values = [h['metrics']['cv'] for h in self.history[-5:]]
        sv_values = [h['metrics']['sv'] for h in self.history[-5:]]
        ax2.bar(x, cv_values, width=0.35, label='CV', color='blue', alpha=0.7)
        ax2.bar([i + 0.35 for i in x], sv_values, width=0.35, label='SV', color='red', alpha=0.7)
        ax2.axhline(y=0, color='black', linestyle='-', linewidth=0.5)
        ax2.set_xticks([i + 0.175 for i in x])
        ax2.set_xticklabels(periods, rotation=45)
        ax2.set_ylabel('偏差值 (元)')
        ax2.set_title('偏差对比')
        ax2.legend()

        # EAC趋势
        ax3 = fig.add_subplot(223)
        eac_values = [h['metrics']['eac'] for h in self.history[-5:]]
        bac_values = [h['bac'] for h in self.history[-5:]]
        ax3.plot(x, eac_values, 'g-o', label='EAC', linewidth=2, markersize=8)
        ax3.plot(x, bac_values, 'm--s', label='BAC', linewidth=2, markersize=8)
        ax3.set_xticks(x)
        ax3.set_xticklabels(periods, rotation=45)
        ax3.set_ylabel('金额 (元)')
        ax3.set_title('成本预测趋势')
        ax3.legend()
        ax3.grid(True, alpha=0.3)

        # 完成情况
        ax4 = fig.add_subplot(224)
        complete_values = [h['metrics']['percent_complete'] for h in self.history[-5:]]
        spent_values = [h['metrics']['percent_spent'] for h in self.history[-5:]]
        ax4.bar([i - 0.2 for i in x], complete_values, width=0.4, label='完成进度', color='blue', alpha=0.7)
        ax4.bar([i + 0.2 for i in x], spent_values, width=0.4, label='成本消耗', color='red', alpha=0.7)
        ax4.set_xticks(x)
        ax4.set_xticklabels(periods, rotation=45)
        ax4.set_ylabel('百分比 (%)')
        ax4.set_title('完成情况对比')
        ax4.legend()

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=comparison_window)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        canvas.draw()

    def new_project(self) -> None:
        """新建项目"""
        if messagebox.askyesno("确认", "是否清空当前数据并开始新项目？"):
            self.reset_inputs()
            self.history.clear()
            self.current_data = None
            self.clear_results()
            self.status_bar.config(text="已创建新项目")

    def reset_inputs(self) -> None:
        """重置输入框"""
        self.entries['pv'].delete(0, tk.END)
        self.entries['pv'].insert(0, "1000")
        self.entries['ac'].delete(0, tk.END)
        self.entries['ac'].insert(0, "1200")
        self.entries['ev'].delete(0, tk.END)
        self.entries['ev'].insert(0, "800")
        self.entries['bac'].delete(0, tk.END)
        self.entries['bac'].insert(0, "5000")
        self.entries['duration'].delete(0, tk.END)
        self.entries['duration'].insert(0, "12")
        self.project_name.delete(0, tk.END)
        self.project_name.insert(0, "新项目")
        self.period_var.set("第1期")

    def clear_results(self) -> None:
        """清空结果显示"""
        self.report_text.delete(1.0, tk.END)
        # 安全地清空所有图表
        for ax in [self.ax1, self.ax2, self.ax3, self.ax4]:
            if ax is not None:
                ax.clear()
        # 安全地刷新画布
        if hasattr(self, 'canvas1') and self.canvas1:
            self.canvas1.draw()
        if hasattr(self, 'canvas2') and self.canvas2:
            self.canvas2.draw()
        if hasattr(self, 'canvas3') and self.canvas3:
            self.canvas3.draw()

    def setup_sample_data(self) -> None:
        """设置示例数据"""
        pv, ac, ev, bac, duration = 3500, 3800, 3200, 10000, 12
        metrics = self.calculate_metrics(pv, ac, ev, bac, duration)
        self.current_data = {
            'pv': pv, 'ac': ac, 'ev': ev, 'bac': bac,
            'duration': duration,
            'metrics': metrics,
            'project_name': '示例项目',
            'period': '第3期',
            'timestamp': datetime.now()
        }

    def load_config(self) -> None:
        """加载配置文件"""
        config_file = 'evm_config.json'
        if os.path.exists(config_file):
            try:
                with open(config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    if 'cpi_weight' in config:
                        self.cpi_weight.set(config['cpi_weight'])
                    if 'risk_factor' in config:
                        self.risk_factor.set(config['risk_factor'])
            except (json.JSONDecodeError, IOError) as e:
                print(f"加载配置文件失败: {e}")

    def save_config(self) -> None:
        """保存配置文件"""
        config = {
            'cpi_weight': self.cpi_weight.get(),
            'risk_factor': self.risk_factor.get()
        }
        try:
            with open('evm_config.json', 'w', encoding='utf-8') as f:
                json.dump(config, f)
        except IOError as e:
            print(f"保存配置文件失败: {e}")

    def on_closing(self) -> None:
        """程序关闭时的处理"""
        self.save_config()
        self.root.quit()
        self.root.destroy()

    def show_help(self) -> None:
        """显示帮助"""
        help_text = """
        挣值分析工具 v3.0 使用说明

        1. 基本功能
           - 输入PV、AC、EV、BAC等基本参数
           - 点击"计算分析"查看挣值指标
           - 自动生成分析报告和图表

        2. 高级功能
           - 历史记录：保存每次分析结果
           - 趋势预测：预测未来绩效趋势
           - 敏感性分析：分析参数变化影响
           - 批量分析：同时分析多个场景

        3. 导出功能
           - 保存报告为文本文件
           - 导出数据到Excel

        4. 快捷键
           - Ctrl+C: 复制
           - Ctrl+V: 粘贴

        更多信息请参考用户手册
        """
        messagebox.showinfo("帮助", help_text)

    def show_about(self) -> None:
        """显示关于信息"""
        about_text = """挣值分析工具 v3.0 (修复版)

        专业版挣值管理分析软件

        功能特性：
        • 完整的挣值指标计算
        • 多维度可视化分析
        • 历史趋势追踪
        • 智能预测和建议

        技术支持：EVM Tool Team
        版本：3.0.1
        """
        messagebox.showinfo("关于", about_text)


def main() -> None:
    """主函数"""
    root = tk.Tk()
    app = AdvancedEVM(root)

    # 居中显示
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{AdvancedEVM.WINDOW_WIDTH}x{AdvancedEVM.WINDOW_HEIGHT}+{x}+{y}')

    root.mainloop()


if __name__ == "__main__":
    main()