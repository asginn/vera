import sys
import os
import pandas as pd
import numpy as np
import matplotlib as mpl
import math
from scipy.spatial import KDTree
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QFileDialog, QMessageBox,
    QVBoxLayout, QWidget, QComboBox, QGroupBox,
    QPushButton, QLabel, QScrollArea, QHBoxLayout
)
from PySide6.QtCore import Qt
from matplotlib.figure import Figure
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib import pyplot as plt
from mpl_toolkits.mplot3d import Axes3D

# 设置全局中文字体支持
mpl.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'KaiTi', 'Arial Unicode MS']
mpl.rcParams['axes.unicode_minus'] = False

# 集料分析参数
CLUSTER_RATIO = 0.5
MAX_MEMORY = 4000
SUBSAMPLE_SIZE = 150000
RANDOM_SEED = 42
K_NEIGHBORS = 20


class ExcelChartApp(QMainWindow):
    def __init__(self):
        super().__init__()

        # 初始化变量
        self.df = None
        self.current_chart = None
        self.chart_canvas = None
        self.analysis_results = None
        self.curvature_results = None
        self.file_info = ""  # 存储文件信息

        # 设置窗口属性
        self.setWindowTitle("三维散点图与集料分析系统")
        self.setGeometry(100, 100, 800, 700)

        # 创建主界面
        self.init_ui()

        # 初始禁用操作按钮
        self.plot_btn.setEnabled(False)
        self.export_btn.setEnabled(False)

    def init_ui(self):
        """创建应用程序界面"""
        # 主布局
        main_widget = QWidget()
        main_layout = QVBoxLayout(main_widget)

        # 文件操作区域
        file_group = self.create_file_group()
        main_layout.addWidget(file_group)

        # 数据选择区域
        data_group = self.create_data_group()
        main_layout.addWidget(data_group)

        # 图表显示区域
        chart_area = self.create_chart_area()
        main_layout.addWidget(chart_area)

        # 操作按钮区域
        button_group = self.create_button_group()
        main_layout.addWidget(button_group)

        self.setCentralWidget(main_widget)

    def create_file_group(self):
        """创建文件操作区域"""
        group = QGroupBox("文件操作")
        layout = QVBoxLayout(group)

        # 打开Excel按钮
        self.open_btn = QPushButton("打开Excel")
        self.open_btn.clicked.connect(self.open_excel)
        layout.addWidget(self.open_btn)

        return group

    def create_data_group(self):
        """创建数据选择区域"""
        group = QGroupBox("数据列选择")
        layout = QVBoxLayout(group)

        # X轴选择
        x_layout = QHBoxLayout()
        x_layout.addWidget(QLabel("X轴:"))
        self.x_axis_combo = QComboBox()
        x_layout.addWidget(self.x_axis_combo)
        layout.addLayout(x_layout)

        # Y轴选择
        y_layout = QHBoxLayout()
        y_layout.addWidget(QLabel("Y轴:"))
        self.y_axis_combo = QComboBox()
        y_layout.addWidget(self.y_axis_combo)
        layout.addLayout(y_layout)

        # Z轴选择
        z_layout = QHBoxLayout()
        z_layout.addWidget(QLabel("Z轴:"))
        self.z_axis_combo = QComboBox()
        z_layout.addWidget(self.z_axis_combo)
        layout.addLayout(z_layout)

        return group

    def create_chart_area(self):
        """创建图表显示区域"""
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)

        # 创建滚动区域的内容部件
        self.scroll_widget = QWidget()
        self.scroll_layout = QVBoxLayout(self.scroll_widget)
        self.scroll_layout.setAlignment(Qt.AlignTop)

        # 设置内容部件
        self.scroll_area.setWidget(self.scroll_widget)

        return self.scroll_area

    def create_button_group(self):
        """创建操作按钮区域"""
        group = QGroupBox("操作")
        layout = QHBoxLayout(group)

        # 生成图表按钮
        self.plot_btn = QPushButton("生成图表")
        self.plot_btn.setEnabled(False)
        self.plot_btn.clicked.connect(self.generate_chart)
        layout.addWidget(self.plot_btn)

        # 导出图表按钮
        self.export_btn = QPushButton("导出图表")
        self.export_btn.setEnabled(False)
        self.export_btn.clicked.connect(self.export_chart)
        layout.addWidget(self.export_btn)

        return group

    def open_excel(self):
        """打开Excel文件并加载数据"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "打开Excel文件", "", "Excel Files (*.xlsx *.xls)"
        )

        if not file_path:
            return

        try:
            # 读取Excel文件
            self.df = pd.read_excel(file_path)

            # 获取文件信息
            file_name = os.path.basename(file_path)
            num_rows, num_cols = self.df.shape
            self.file_info = f"文件: {file_name}\n位置: {file_path}\n行数: {num_rows}, 列数: {num_cols}"

            # 清除旧数据并填充列名
            self.x_axis_combo.clear()
            self.y_axis_combo.clear()
            self.z_axis_combo.clear()

            # 添加所有列到下拉框
            for column in self.df.columns:
                self.x_axis_combo.addItem(column)
                self.y_axis_combo.addItem(column)
                self.z_axis_combo.addItem(column)

            # 启用操作按钮
            self.plot_btn.setEnabled(True)
            self.export_btn.setEnabled(False)

            # 清除旧图表
            self.clear_chart_area()

            # 显示包含详细信息的成功消息
            QMessageBox.information(self, "成功",
                                    f"Excel文件加载成功！\n\n{self.file_info}")

        except Exception as e:
            QMessageBox.critical(self, "错误", f"无法读取Excel文件:\n{str(e)}")

    def generate_chart(self):
        """根据选择的参数生成三维散点图，并在图表上显示分析结果"""
        # 获取选中的轴
        x_col = self.x_axis_combo.currentText()
        y_col = self.y_axis_combo.currentText()
        z_col = self.z_axis_combo.currentText()

        if not x_col or not y_col or not z_col:
            QMessageBox.warning(self, "警告", "请选择X轴、Y轴和Z轴数据列！")
            return

        # 清除旧图表
        self.clear_chart_area()

        try:
            # ===== 执行形状分析（使用完整数据集） =====
            points = self.df[[x_col, y_col, z_col]].values
            shape_result = self.classify_shape(points)

            # ===== 如果是普通型，执行曲率分析 =====
            curvature_result = ""
            if shape_result['集料类型'] == "普通型":
                curvatures, max_curvatures, gaussian_curvatures = self.compute_curvatures(points, k=K_NEIGHBORS)
                max_curvature_avg = np.mean(max_curvatures)
                gaussian_curvature_std = np.std(gaussian_curvatures)
                curvature_result = (f"\n=== 曲率分析结果 ===\n"
                                    f"棱角性: {max_curvature_avg:.6f}\n"
                                    f"纹理: {gaussian_curvature_std:.6e}")

            # ===== 准备图表上显示的分析结果文本 =====
            analysis_text = (f"集料类型: {shape_result['集料类型']}\n"
                             f"长宽比(L/W): {shape_result['长宽比(L/W)']:.4f}\n"
                             f"高宽比(D/W): {shape_result['高宽比(D/W)']:.4f}")

            if shape_result['球度系数'] is not None:
                analysis_text += f"\n球度系数: {shape_result['球度系数']:.4f}"

            analysis_text += curvature_result

            # ===== 绘图数据采样（约1000个点） =====
            plot_points = points
            if len(points) > 1000:
                indices = np.random.choice(len(points), 1000, replace=False)
                plot_points = points[indices]

            x_data = plot_points[:, 0]
            y_data = plot_points[:, 1]
            z_data = plot_points[:, 2]

            # ===== 创建三维图表 =====
            fig = Figure(figsize=(9, 7))  # 稍大的图表以容纳文本
            ax = fig.add_subplot(111, projection='3d')

            # 创建散点图
            scatter = ax.scatter(
                x_data,
                y_data,
                z_data,
                c=z_data,
                cmap='viridis',
                s=50,
                alpha=0.7,
                edgecolors='w',
                linewidths=0.5,
                depthshade=True
            )

            # 添加颜色条
            cbar = fig.colorbar(scatter, ax=ax, pad=0.1)
            cbar.set_label(z_col, fontsize=10)

            # 设置标题和标签
            ax.set_title(f'三维散点图', fontsize=12, fontname='SimHei', y=0.92)
            ax.set_xlabel(x_col, fontsize=10, labelpad=10, fontname='SimHei')
            ax.set_ylabel(y_col, fontsize=10, labelpad=10, fontname='SimHei')
            ax.set_zlabel(z_col, fontsize=10, labelpad=10, fontname='SimHei')

            # 添加网格
            ax.grid(True, linestyle='--', alpha=0.5)

            # 设置初始视角
            ax.view_init(elev=25, azim=-45)

            # ===== 在图表左侧添加分析结果文本 =====
            # 使用text2D在图表区域内添加文本（位置更靠左）
            ax.text2D(
                0.001, 0.95,  # 位置：左侧0.1%，顶部95%
                analysis_text,
                transform=ax.transAxes,  # 使用坐标轴变换
                fontsize=10,  # 稍小的字体以适应更多内容
                family='SimHei',
                verticalalignment='top',
                horizontalalignment='left',  # 左对齐
                bbox=dict(
                    facecolor='white',
                    alpha=0.8,
                    edgecolor='gray',
                    boxstyle='round,pad=0.5'
                )
            )

            # 优化布局
            fig.tight_layout()

            # 创建画布并添加到滚动区域
            self.chart_canvas = FigureCanvas(fig)
            self.scroll_layout.addWidget(self.chart_canvas)

            # 保存当前图表引用
            self.current_chart = fig

            # 启用导出按钮
            self.export_btn.setEnabled(True)

            QMessageBox.information(self, "成功", "三维散点图生成成功！")

        except Exception as e:
            QMessageBox.critical(self, "错误", f"生成图表时出错:\n{str(e)}")

    # ==================== 集料分析函数 ====================
    def classify_shape(self, points):
        """形状分类"""
        # 使用更稳定的数值计算
        ranges = np.ptp(points.astype(np.float64), axis=0)
        sorted_ranges = np.sort(ranges)[::-1]  # 降序排序
        L, W, D = sorted_ranges

        # 添加微小值避免除零
        epsilon = 1e-10
        lw_ratio = L / (W + epsilon)
        dw_ratio = D / (W + epsilon)

        # 形状分类标准
        if lw_ratio >= 3 and dw_ratio <= 0.3:
            category = "针片状"
            sphericity = None
        elif lw_ratio >= 3:
            category = "针状"
            sphericity = None
        elif dw_ratio <= 0.3:
            category = "片状"
            sphericity = None
        else:
            category = "普通型"
            sphericity = math.sqrt((W * D) / L ** 2)

        return {
            '长宽比(L/W)': lw_ratio,
            '高宽比(D/W)': dw_ratio,
            '集料类型': category,
            '球度系数': sphericity
        }

    def compute_curvatures(self, points, k=10):
        """
        对点云中每个点计算局部曲率和高斯曲率
        """
        tree = KDTree(points)
        curvatures = []
        max_curvatures = []
        gaussian_curvatures = []

        for point in points:
            # 查找当前点的k个邻域点
            distances, idx = tree.query(point, k=k)
            neighbors = points[idx]
            # 计算邻域点均值
            mean_neighbor = np.mean(neighbors, axis=0)
            # 计算协方差矩阵
            cov = np.cov((neighbors - mean_neighbor).T)
            # 对协方差矩阵求特征值（已排序为升序）
            eigvals = np.linalg.eigvalsh(cov)

            # 计算曲率（最小特征值 / 特征值之和）
            curvature = eigvals[0] / np.sum(eigvals) if np.sum(eigvals) > 0 else 0
            curvatures.append(curvature)

            # 最大曲率（最大特征值）
            max_curvature = np.max(eigvals)
            max_curvatures.append(max_curvature)

            # 高斯曲率（最小特征值 * 次小特征值）
            gaussian_curvature = eigvals[0] * eigvals[1] if len(eigvals) > 1 else 0
            gaussian_curvatures.append(gaussian_curvature)

        return np.array(curvatures), np.array(max_curvatures), np.array(gaussian_curvatures)

    def export_chart(self):
        """导出当前图表为图片文件"""
        if not self.current_chart:
            QMessageBox.warning(self, "警告", "没有可导出的图表！")
            return

        # 获取保存路径
        file_path, selected_filter = QFileDialog.getSaveFileName(
            self, "保存图表", "chart", "PNG 图像 (*.png);;JPEG 图像 (*.jpg);;所有文件 (*)"
        )

        if not file_path:
            return

        # 根据选择的过滤器添加扩展名
        if selected_filter == "PNG 图像 (*.png)" and not file_path.endswith('.png'):
            file_path += '.png'
        elif selected_filter == "JPEG 图像 (*.jpg)" and not file_path.endswith(('.jpg', '.jpeg')):
            file_path += '.jpg'

        # 保存图表
        try:
            self.current_chart.savefig(file_path, dpi=300, bbox_inches='tight', pad_inches=0.3)
            QMessageBox.information(self, "成功", f"图表已保存到:\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"保存图表失败:\n{str(e)}")

    def clear_chart_area(self):
        """清除图表区域内容"""
        # 移除所有子部件
        while self.scroll_layout.count():
            child = self.scroll_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()

        self.current_chart = None
        self.chart_canvas = None


if __name__ == "__main__":
    app = QApplication(sys.argv)

    # 创建应用实例
    excel_app = ExcelChartApp()
    excel_app.show()

    sys.exit(app.exec())