import fitz  # PyMuPDF
import io
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageDraw


# ==================== 工具函数 ====================

def get_resource_path(relative_path: str) -> str:
    """获取资源文件路径（兼容 PyInstaller 打包）"""
    if getattr(sys, 'frozen', False):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath('.'), relative_path)


def pdf_page_to_image(pdf_file: str, page_num: int = 0, resolution: int = 300) -> Image.Image:
    """将 PDF 指定页转为高清图片"""
    doc = fitz.open(pdf_file)
    page = doc[page_num]
    zoom = resolution / 72
    matrix = fitz.Matrix(zoom, zoom)
    pixmap = page.get_pixmap(matrix=matrix)
    result = Image.open(io.BytesIO(pixmap.tobytes("png")))
    doc.close()
    return result


def rgb_to_hex_string(red: int, green: int, blue: int) -> str:
    """RGB 转 HEX 字符串"""
    return f"{red:02X}{green:02X}{blue:02X}"


def sample_pixel(image: Image.Image, px: int, py: int) -> tuple[int, int, int]:
    """安全采样像素，返回 RGB 元组"""
    pixel: tuple[int, ...] = image.getpixel((px, py))  # type: ignore[assignment]
    return int(pixel[0]), int(pixel[1]), int(pixel[2])


# ==================== 颜色归一化 ====================

NCAP_STANDARD_COLORS: dict[str, tuple[int, int, int]] = {
    "Green":  (22, 150, 60),
    "Yellow": (216, 210, 2),
    "Orange": (209, 96, 0),
    "Brown":  (151, 71, 6),
    "Red":    (255, 0, 0),
    "N/A":   (205, 205, 205),
}


def color_distance_rgb(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
    return sum((a - b) ** 2 for a, b in zip(c1, c2)) ** 0.5


def normalize_color(r: int, g: int, b: int) -> tuple[str, tuple[int, int, int]]:
    sampled = (r, g, b)
    best_name = "Unknown"
    best_rgb: tuple[int, int, int] = (0, 0, 0)
    min_dist = float("inf")
    for name, ref_rgb in NCAP_STANDARD_COLORS.items():
        dist = color_distance_rgb(sampled, ref_rgb)
        if dist < min_dist:
            min_dist = dist
            best_name = name
            best_rgb = ref_rgb
    return best_name, best_rgb


# ==================== Excel 写入 ====================

def _build_row(
    ws: Any,
    row_idx: int,
    label: str,
    raw_r: int, raw_g: int, raw_b: int,
    norm_name: str, norm_r: int, norm_g: int, norm_b: int,
) -> None:
    """向 worksheet 写入一行采样结果"""
    raw_hex = rgb_to_hex_string(raw_r, raw_g, raw_b)
    norm_hex = rgb_to_hex_string(norm_r, norm_g, norm_b)

    ws.cell(row=row_idx, column=1,  value=label)
    ws.cell(row=row_idx, column=2,  value=raw_r)
    ws.cell(row=row_idx, column=3,  value=raw_g)
    ws.cell(row=row_idx, column=4,  value=raw_b)
    ws.cell(row=row_idx, column=5,  value=raw_hex)

    raw_preview = ws.cell(row=row_idx, column=6, value="")
    raw_preview.fill = PatternFill(
        start_color=raw_hex, end_color=raw_hex, fill_type="solid"
    )

    ws.cell(row=row_idx, column=7,  value=norm_name)
    ws.cell(row=row_idx, column=8,  value=norm_r)
    ws.cell(row=row_idx, column=9,  value=norm_g)
    ws.cell(row=row_idx, column=10, value=norm_b)
    ws.cell(row=row_idx, column=11, value=norm_hex)

    norm_preview = ws.cell(row=row_idx, column=12, value=norm_name)
    norm_preview.fill = PatternFill(
        start_color=norm_hex, end_color=norm_hex, fill_type="solid"
    )
    brightness = 0.299 * norm_r + 0.587 * norm_g + 0.114 * norm_b
    text_color = "000000" if brightness > 128 else "FFFFFF"
    norm_preview.font = Font(color=text_color, bold=True)


def write_colors_to_excel(
    color_data: list[tuple[str, int, int, int, str, int, int, int]],
    excel_path: str,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    assert worksheet is not None
    worksheet.title = "颜色采样结果"

    headers = [
        "位置",
        "R(原始)", "G(原始)", "B(原始)", "HEX(原始)",
        "原始颜色",
        "归一化结果",
        "R", "G", "B", "HEX",
        "颜色预览"
    ]
    header_font = Font(bold=True)
    for col_idx, label in enumerate(headers, 1):
        cell = worksheet.cell(row=1, column=col_idx, value=label)
        cell.font = header_font

    for row_idx, item in enumerate(color_data, start=2):
        (label_name,
         raw_r, raw_g, raw_b,
         norm_name, norm_r, norm_g, norm_b) = item

        _build_row(
            worksheet, row_idx, label_name,
            raw_r, raw_g, raw_b,
            norm_name, norm_r, norm_g, norm_b,
        )

    col_widths = {
        'A': 22, 'B': 10, 'C': 10, 'D': 10, 'E': 12,
        'F': 12, 'G': 14, 'H': 8, 'I': 8, 'J': 8,
        'K': 12, 'L': 15
    }
    for col_letter, width in col_widths.items():
        worksheet.column_dimensions[col_letter].width = width

    workbook.save(excel_path)
    print(f"Excel 已保存到: {excel_path}")


# ==================== 预览标记 ====================

def draw_markers_on_image(
    image: Image.Image,
    points: list[tuple[str, int, int]],
    save_file: str = "preview.png",
) -> None:
    drawer = ImageDraw.Draw(image)
    radius = 5
    for name, cx, cy in points:
        drawer.ellipse(
            [cx - radius, cy - radius, cx + radius, cy + radius],
            outline="red", width=4
        )
        drawer.text((cx + radius + 5, cy - 10), name, fill="red")
    image.save(save_file)
    print(f"标记预览图已保存到: {save_file}")


# ==================== GUI 交互 ====================

def select_pdf_file() -> str | None:
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(
        title="选择 Euro NCAP 报告 PDF",
        filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
    )
    root.destroy()
    return file_path if file_path else None


def select_save_path(default_name: str) -> str | None:
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.asksaveasfilename(
        title="选择 Excel 保存位置",
        defaultextension=".xlsx",
        initialfile=default_name,
        filetypes=[("Excel 文件", "*.xlsx")],
    )
    root.destroy()
    return file_path if file_path else None


def ask_page_index() -> int | None:
    root = tk.Tk()
    root.withdraw()
    page = simpledialog.askinteger(
        "选择页面",
        "请输入评分图所在页码（从 1 开始）：\n\n"
        "提示：\n"
        "  2024-2026 版报告 → 通常第 3 页\n"
        "  2020-2023 版报告 → 通常第 2 页\n"
        "  可先用 PDF 阅读器确认",
        initialvalue=3,
        minvalue=1,
        maxvalue=50,
    )
    root.destroy()
    return page


# ==================== 主程序 ====================

if __name__ == "__main__":

    # ---------- 1. 交互式选择文件 ----------
    PDF_PATH = select_pdf_file()
    if not PDF_PATH:
        print("未选择文件，程序退出。")
        exit(0)

    base_name = os.path.splitext(os.path.basename(PDF_PATH))[0]
    default_excel = os.path.join(os.path.dirname(PDF_PATH), f"{base_name}.xlsx")

    OUTPUT_EXCEL = select_save_path(default_excel)
    if not OUTPUT_EXCEL:
        print("未选择保存位置，程序退出。")
        exit(0)

    PAGE_INDEX_INPUT = ask_page_index()
    if PAGE_INDEX_INPUT is None:
        print("未输入页码，程序退出。")
        exit(0)

    PAGE_INDEX = PAGE_INDEX_INPUT - 1
    DPI = 300

    # ---------- 2. 执行分析 ----------
    page_image = pdf_page_to_image(PDF_PATH, PAGE_INDEX, DPI)
    print(f"页面尺寸: {page_image.size[0]} x {page_image.size[1]} 像素")

    sample_points: list[tuple[str, int, int]] = [
        # MPDB - 主驾
        ("MPDB_Dvr_Head",     595, 1105),
        ("MPDB_Dvr_Chest",    595, 1140),
        ("MPDB_Dvr_Pelvis",   602, 1208),
        ("MPDB_Dvr_Leg",      622, 1250),
        ("MPDB_Dvr_Foot",     631, 1290),
        # MPDB - 副驾
        ("MPDB_FP_Head",      500, 1135),
        ("MPDB_FP_Chest",     509, 1165),
        ("MPDB_FP_Pelvis",    505, 1237),
        ("MPDB_FP_Leg",       563, 1260),
        ("MPDB_FP_Foot",      584, 1304),
        # FWDB - 主驾
        ("FWDB_Dvr_Head",    2102, 1107),
        ("FWDB_Dvr_Chest",   2101, 1150),
        ("FWDB_Dvr_Pelvis",  2110, 1210),
        ("FWDB_Dvr_Leg",     2132, 1250),
        ("FWDB_Dvr_Foot",    2140, 1283),
        # FWDB - Q10
        ("FWDB_Q10_Head",    1923, 1072),
        ("FWDB_Q10_Chest",   1936, 1107),
        ("FWDB_Q10_Pelvis",  1930, 1162),
        ("FWDB_Q10_Leg",     1950, 1199),
        ("FWDB_Q10_Foot",    1960, 1246),
        # AEMDB - 主驾
        ("AEMDB_Dvr_Head",    779, 1769),
        ("AEMDB_Dvr_Chest",   779, 1810),
        ("AEMDB_Dvr_Pelvis",  785, 1875),
        ("AEMDB_Dvr_Leg",     805, 1915),
        ("AEMDB_Dvr_Foot",    815, 1958),
        # SPI - 主驾
        ("SPI_Dvr_Head",     1915, 1769),
        ("SPI_Dvr_Chest",    1911, 1810),
        ("SPI_Dvr_Pelvis",   1920, 1875),
        ("SPI_Dvr_Leg",      1940, 1915),
        ("SPI_Dvr_Foot",     1952, 1958),
        # Far_Side
        ("Far_Side_Red",      540, 2390),
        ("Far_Side_Orange",   572, 2390),
        ("Far_Side_Yellow",   605, 2390),
        ("Far_Side_Green",    637, 2390),
        # O2O
        ("O2O",              1843, 2186),
        # Rear_Impact
        ("Rear_Imp_Rear",     643, 2875),
        ("Rear_Imp_Front",   1778, 2875),
    ]

    marker_image = pdf_page_to_image(PDF_PATH, PAGE_INDEX, DPI)
    draw_markers_on_image(
        marker_image, sample_points,
        os.path.join(os.path.dirname(OUTPUT_EXCEL), "preview_marked.png")
    )

    results: list[tuple[str, int, int, int, str, int, int, int]] = []
    for point_name, px, py in sample_points:
        sr, sg, sb = sample_pixel(page_image, px, py)
        norm_name, (norm_r, norm_g, norm_b) = normalize_color(sr, sg, sb)
        results.append((point_name, sr, sg, sb, norm_name, norm_r, norm_g, norm_b))
        print(f"  {point_name:25s}  "
              f"原始=({sr:3d},{sg:3d},{sb:3d})  "
              f"→ {norm_name:8s} ({norm_r:3d},{norm_g:3d},{norm_b:3d})")

    write_colors_to_excel(results, OUTPUT_EXCEL)

    # ---------- 3. 完成提示 ----------
    messagebox.showinfo("完成", f"分析完成！\n\n结果已保存到：\n{OUTPUT_EXCEL}")
    print("全部完成！")
