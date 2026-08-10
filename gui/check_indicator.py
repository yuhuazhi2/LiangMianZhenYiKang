# -*- coding: utf-8 -*-
"""
大号复选框指示器图像模块
========================

本模块用于解决 Windows 下 tkinter 传统复选框太小、难以看清的问题。

背景问题:
  Windows 下经典 tk.Checkbutton 的勾选框为系统固定大小（约13px），
  无法通过字体或样式放大，在窗体放大或高分屏下显得很小，不易辨认。

解决方案:
  用 tk.PhotoImage 自绘 2 倍大的复选框图像，结合
  indicatoron=False + image/selectimage 使用，实现:
    - 未选中: 浅灰空心方框 □
    - 选中:   深灰方框 + 绿色粗对勾 ☑

用法示例（请参考 gui/db_dialog.py 中的实际用法）:
    from gui.check_indicator import create_check_images

    # 重要: 必须将返回的图像保存为实例属性，
    # 否则 tk.PhotoImage 会被垃圾回收导致图像空白！
    self._check_imgs = create_check_images()
    tk.Checkbutton(parent, text="选项文字",
                   image=self._check_imgs[0],
                   selectimage=self._check_imgs[1],
                   indicatoron=False, compound="left").pack()
"""
import tkinter as tk

# ============================================================
# 绘制常量
# ============================================================

# 背景色（与主界面全局浅灰背景一致）
_BG = "#F0F2F5"
# 复选框边长（像素）: 约系统默认13px的2倍
_SIZE = 26
# 边框粗细（像素）
_BORDER = 3
# 对勾颜色（绿色）
_CHECK_COLOR = "#2E9E44"


def _bresenham(p0, p1):
    """
    Bresenham 直线算法（私有工具函数）

    作用:
      给定两个端点坐标，计算两点间所有经过的像素坐标点列表，
      用于在 tk.PhotoImage 上绘制一条实线（如对勾的线段）。

    参数:
        p0: 起点坐标 (x0, y0)
        p1: 终点坐标 (x1, y1)

    返回:
        像素坐标点列表 [(x, y), (x, y), ...]

    说明:
      Bresenham 算法是计算机图形学中经典的直线光栅化算法，
      通过整数运算高效地确定一条直线应经过的像素点，
      避免浮点运算和锯齿。
    """
    x0, y0 = p0
    x1, y1 = p1
    dx = abs(x1 - x0)            # X 方向距离
    dy = -abs(y1 - y0)           # Y 方向距离（取负，算法需要）
    sx = 1 if x0 < x1 else -1    # X 步进方向
    sy = 1 if y0 < y1 else -1    # Y 步进方向
    err = dx + dy                # 初始误差项
    points = []
    while True:
        points.append((x0, y0))
        if x0 == x1 and y0 == y1:
            break                # 到达终点
        e2 = 2 * err
        # 根据误差方向决定沿 X 方向步进
        if e2 >= dy:
            err += dy
            x0 += sx
        # 根据误差方向决定沿 Y 方向步进
        if e2 <= dx:
            err += dx
            y0 += sy
    return points


def _draw_frame(img, color, size, border):
    """
    在图像上绘制空心方框边框（私有工具函数）。

    参数:
        img:    tk.PhotoImage 图像对象（已填充背景色）
        color:  边框颜色（如 "#B0B8C4"）
        size:   图像边长（像素）
        border: 边框粗细（像素）

    说明:
      通过对图像四个边缘矩形区域填充颜色实现方框，
      中间部分保持背景色，形成空心方框效果。
    """
    img.put(color, to=(0, 0, size, border))             # 上边框
    img.put(color, to=(0, size - border, size, size))   # 下边框
    img.put(color, to=(0, 0, border, size))             # 左边框
    img.put(color, to=(size - border, 0, size, size))   # 右边框


def create_check_images(bg=_BG, size=_SIZE):
    """
    创建 (未选中图像, 选中图像) 两个复选框图像。

    参数:
        bg:   背景色（默认与主界面一致 #F0F2F5）
        size: 图像边长像素（默认26，约为系统默认的2倍）

    返回:
        (uncheck_image, check_image) 元组:
          - uncheck_image: 未选中状态图像（浅灰空心方框）
          - check_image:   选中状态图像（深灰方框 + 绿色粗对勾）

    重要提示:
      tk.PhotoImage 必须在引用存活期间保留，
      请将返回值保存为调用方的实例属性（如 self.xxx），
      否则图像会被垃圾回收导致显示为空白！
    """
    # ---- 未选中图像: 浅灰空心方框 ----
    uncheck = tk.PhotoImage(width=size, height=size)
    uncheck.put(bg, to=(0, 0, size, size))                  # 填充背景色
    _draw_frame(uncheck, "#B0B8C4", size, _BORDER)          # 绘制浅灰边框

    # ---- 选中图像: 深灰方框 + 绿色粗对勾 ----
    check = tk.PhotoImage(width=size, height=size)
    check.put(bg, to=(0, 0, size, size))
    _draw_frame(check, "#4A5568", size, _BORDER)            # 绘制深灰边框

    # 对勾由两段线段组成（类似 "✓" 的两笔），线段粗细 2px:
    #   线段1: 左上斜向右下（0.22,0.55) → (0.42,0.75)
    #   线段2: 右上斜向右上（0.42,0.75) → (0.80,0.28)
    p1 = _bresenham((int(size * 0.22), int(size * 0.55)),
                    (int(size * 0.42), int(size * 0.75)))
    p2 = _bresenham((int(size * 0.42), int(size * 0.75)),
                    (int(size * 0.80), int(size * 0.28)))
    # 将两条线段的所有像素点填充为绿色（每个点画2x2像素，使线条加粗）
    for (x, y) in p1 + p2:
        check.put(_CHECK_COLOR, to=(x, y, x + 2, y + 2))

    return uncheck, check