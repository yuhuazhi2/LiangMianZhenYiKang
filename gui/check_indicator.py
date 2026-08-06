# -*- coding: utf-8 -*-
"""
大号复选框指示器图像（未选中□ / 选中☑）。

Windows 下经典 tk.Checkbutton 的勾选框为系统固定大小（约13px），
无法通过字体或样式放大。本模块用 tk.PhotoImage 自绘2倍大复选框图像，
结合 indicatoron=False + image/selectimage 使用，实现：
  - 未选中: 浅灰空心方框
  - 选中:  深灰方框 + 绿色粗对勾
"""
import tkinter as tk

_BG = "#F0F2F5"       # 与全局浅灰背景一致
_SIZE = 26            # 约系统默认13px的2倍
_BORDER = 3           # 边框粗细(px)
_CHECK_COLOR = "#2E9E44"   # 对勾绿色


def _bresenham(p0, p1):
    """Bresenham直线算法，返回两点间像素坐标列表"""
    x0, y0 = p0
    x1, y1 = p1
    dx = abs(x1 - x0)
    dy = -abs(y1 - y0)
    sx = 1 if x0 < x1 else -1
    sy = 1 if y0 < y1 else -1
    err = dx + dy
    points = []
    while True:
        points.append((x0, y0))
        if x0 == x1 and y0 == y1:
            break
        e2 = 2 * err
        if e2 >= dy:
            err += dy
            x0 += sx
        if e2 <= dx:
            err += dx
            y0 += sy
    return points


def _draw_frame(img, color, size, border):
    """绘制空心方框边框"""
    img.put(color, to=(0, 0, size, border))              # 上
    img.put(color, to=(0, size - border, size, size))    # 下
    img.put(color, to=(0, 0, border, size))              # 左
    img.put(color, to=(size - border, 0, size, size))    # 右


def create_check_images(bg=_BG, size=_SIZE):
    """
    创建 (未选中图像, 选中图像)。
    注意：tk.PhotoImage 必须在引用存活期间保留，请将返回值
    保存为调用方的实例属性，否则图像会被垃圾回收导致空白。
    """
    # --- 未选中: 浅灰空心方框 ---
    uncheck = tk.PhotoImage(width=size, height=size)
    uncheck.put(bg, to=(0, 0, size, size))
    _draw_frame(uncheck, "#B0B8C4", size, _BORDER)

    # --- 选中: 深灰方框 + 绿色粗对勾 ---
    check = tk.PhotoImage(width=size, height=size)
    check.put(bg, to=(0, 0, size, size))
    _draw_frame(check, "#4A5568", size, _BORDER)

    # 对勾由两段线段组成，线段粗细2px
    p1 = _bresenham((int(size * 0.22), int(size * 0.55)),
                    (int(size * 0.42), int(size * 0.75)))
    p2 = _bresenham((int(size * 0.42), int(size * 0.75)),
                    (int(size * 0.80), int(size * 0.28)))
    for (x, y) in p1 + p2:
        check.put(_CHECK_COLOR, to=(x, y, x + 2, y + 2))

    return uncheck, check