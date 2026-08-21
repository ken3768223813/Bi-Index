# -*- coding: utf-8 -*-
"""Power BI 全量下载 v8.0（独立单文件版）。

每个供应商下载 10 份 Excel：
1. Supplier Quality Overview
2. Commodity Class
3. Line Claim Report
4-9. IN10 / IT10 / VN10 各两份 Vendor Rating 报表
10. Market Claim Report

本文件不导入任何 6.x/7.x 脚本或 .pyc 缓存。运行前请：
- 在 Microsoft Edge 中打开 Power BI 报表，并让报表窗口保持在最前台；
- 保持 Windows 显示缩放和 Power BI 页面布局与校准时一致（2560×1440）；
- 不要在运行期间操作鼠标、键盘或切换窗口；
- 紧急停止时，把鼠标迅速移到屏幕左上角（PyAutoGUI FAILSAFE）。

可选环境变量：
- BI_ONLY_SUPPLIER=ITV0019351             只运行一个供应商
- BI_START_FROM_SUPPLIER=ITV0019351       从该供应商开始（包含该供应商）
- BI_TEST_SUPPLIERS=VN09048,VN00174       只运行逗号分隔的小批量
"""

from __future__ import annotations

import glob
import hashlib
import os
import re
import sys
import time
from datetime import datetime
from itertools import combinations
from pathlib import Path

import pyautogui
import pyperclip
import pytesseract
from PIL import Image, ImageOps
from pytesseract import Output


# 避免 Windows 控制台不支持 emoji 时因打印日志中断自动化。
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, OSError):
            pass

pyautogui.FAILSAFE = True

PROJECT_DIR = Path(__file__).resolve().parent
DEBUG_DIR = PROJECT_DIR / "bi_debug"
DOWNLOAD_DIR = Path(r"D:\Users\lenovo\Downloads")
TESSERACT_CMD = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
pytesseract.pytesseract.tesseract_cmd = str(TESSERACT_CMD)


SUPPLIERS = [
    "ZSU0026419", "ZSU0026947", "ZSU0027349", "ZSU0026820", "ZSU0027077",
    "ZSU0021807", "ZSU0026774", "ZSU0026985", "ZSU0025988", "ZSU0025911",
    "ZSU0024831", "ZSU0023634", "ITMD10793", "IN0000C228", "ZSU0022319",
    "ITMD10655", "ZSU0023710", "IT4392478", "IT4546699", "IT6341150",
    "IT8956414", "ITMD10689", "ITMD10693", "ITMD10698", "ITMD10704",
    "ITMD10708", "ITMD10732", "ITMD10738", "ITMD10740", "ITMD10761",
    "ITMD10798", "ITMD10844", "ITMD10855", "ITMD10877", "ITMD10890",
    "ITMD10907", "ITMD10915", "ITV0013495", "ITV0014522", "VN09048",
    "ITMD10487", "ITMD10790", "ITV0015479", "ITV0015501", "ITV0016082",
    "ITV0016303", "ITV0016632", "ITV0017811", "ITV0019351", "ZSU0022654",
    "ITMD10380", "ITMD10426", "ITMD10497", "ITMD10777", "ITMD10936",
    "ITV0013271", "ITMD10486", "ITMD10814", "ITV0014680", "ITV0015822",
    "ITV0020910", "ZSU0022315", "ITMD10696", "ITV0012912", "ITV0018726",
    "ITV0020409", "ITV0020884", "ZSU0022347", "ZSU0023195", "ITV0015622",
    "ZSU0022469", "ITV0014853", "ITV0019340", "ZSU0021583", "ZSU0024079",
    "ZSU0024054", "VN00174", "ITV0013022", "VN00138", "VN00151",
    "ITV0013952", "ITV0018586", "VN00119", "VN00173", "VN00339",
    "ITAP100065", "IN0000L023", "IN0000Z004", "IN00033383", "IN00033161",
    "IN0000C029", "IN0000J027",
]

ORG_COUNTRIES = ("IN10", "IT10", "VN10")

# 以下坐标已按当前 Power BI 页面（2560×1440）校准。
CLICK_BLANK_POS = (2470, 650)
KPI_REGION = (1657, 573, 212, 136)
SUPPLIER_SEARCHBOX_POS = (1584, 404)  # 用户确认：必须保留 y=404
SUPPLIER_FIRST_ROW_REGION = (1200, 464, 700, 32)
SUPPLIER_FIRST_ROW_POS = (1350, 483)
SUPPLIER_DEBUG_REGION = (1150, 320, 850, 260)
SUPPLIER_ANCHOR_FALLBACK_POS = (991, 294)
SUPPLIER_CLEAR_BTN_POS = (1720, 375)

SUPPLIER_ANCHOR_IMAGE = Path(r"D:\python\Bi\DOSSOER.png")
SUPPLIER_ANCHOR_CONFIDENCE = 0.75

ANCHOR_IMAGES = {
    "Supplier Quality Overview": Path(r"D:\python\Bi\Supplier Quality Overview.png"),
    "Commodity Class": Path(r"D:\python\Bi\Commodity Class.png"),
    "Line Claim Report": Path(r"D:\python\Bi\Line Claim.png"),
    "Vendor Rating": Path(r"D:\python\Bi\Vendor Rating.png"),
    "Market Claim Report": Path(r"D:\python\Bi\Market Claim Report.png"),
}

EXPORT_PLAN = [
    {"name": "Supplier Quality Overview", "dx": 1099, "dy": 127, "extra_up": 100, "down_times": 4},
    {"name": "Commodity Class", "dx": 1250, "dy": 167, "extra_up": 130, "down_times": 4},
    {"name": "Line Claim Report", "dx": 1402, "dy": 257, "extra_up": 250, "down_times": 4},
    {"name": "Vendor Rating", "dx": 622, "dy": 257, "extra_up": 110, "down_times": 4},
    {"name": "Vendor Rating Only", "dx": 1732, "dy": 252, "extra_up": 100, "down_times": 4},
    {"name": "Market Claim Report", "dx": 1446, "dy": 144, "extra_up": 120, "down_times": 4},
]

CONFIDENCE = 0.75
SCROLL_STEP = -900
MAX_SCROLLS = 45
MENU_OPEN_WAIT = 0.35
DOWN_PAUSE = 0.18
EXPORT_DIALOG_WAIT = 0.8
AFTER_EXPORT_WAIT = 1.0
DOWNLOAD_TIMEOUT = 120
BI_REFRESH_TIMEOUT = 50
SUPPLIER_OPEN_WAIT = 0.7
SUPPLIER_MATCH_TIMEOUT = 35
SUPPLIER_MATCH_POLL = 0.7
SUPPLIER_STABLE_READS = 2
SUPPLIER_VERIFY_TIMEOUT = 12
SUPPLIER_SELECT_RETRY = 3
ORG_COUNTRY_FIND_TIMEOUT = 12
ORG_COUNTRY_REFRESH_TIMEOUT = 50
ORG_COUNTRY_STABLE_READS = 3
ORG_COUNTRY_SELECT_RETRY = 3

SUPPLIER_FIND_REGEX = re.compile(
    r"(?:ZSU\d{7}|ITMD\d{5}|ITV\d{7}|ITAP\d{6}|IT\d{7}|IN[0-9A-Z]{8}|VN\d{5})"
)
SUPPLIER_FULL_REGEX = re.compile(
    r"^(?:ZSU\d{7}|ITMD\d{5}|ITV\d{7}|ITAP\d{6}|IT\d{7}|IN[0-9A-Z]{8}|VN\d{5})$"
)

OCR_EQUIVALENT_GROUPS = (
    frozenset("0OQ"),
    frozenset("1IL"),
    frozenset("2Z"),
    frozenset("5S"),
    frozenset("6G"),
    frozenset("8B"),
)


class ForegroundSafetyError(RuntimeError):
    """Power BI 不是前台窗口时停止键盘操作，防止代码被意外覆盖。"""


def validate_suppliers(suppliers: list[str]) -> None:
    invalid = [code for code in suppliers if not SUPPLIER_FULL_REGEX.fullmatch(code)]
    duplicates = sorted({code for code in suppliers if suppliers.count(code) > 1})
    if invalid:
        raise ValueError(f"供应商代码格式不合法：{invalid}")
    if duplicates:
        raise ValueError(f"供应商代码存在重复：{duplicates}")


def active_suppliers() -> list[str]:
    """测试列表优先，其次单供应商，再次从指定供应商继续。"""
    test_value = os.getenv("BI_TEST_SUPPLIERS", "").strip()
    only = os.getenv("BI_ONLY_SUPPLIER", "").strip().upper()
    start_from = os.getenv("BI_START_FROM_SUPPLIER", "").strip().upper()

    if test_value:
        requested = [code.strip().upper() for code in test_value.split(",") if code.strip()]
        unknown = [code for code in requested if code not in SUPPLIERS]
        if unknown:
            raise ValueError(f"BI_TEST_SUPPLIERS 中存在未配置的供应商：{unknown}")
        if len(set(requested)) != len(requested):
            raise ValueError("BI_TEST_SUPPLIERS 中存在重复代码")
        print(f"小批量测试：{', '.join(requested)}")
        return requested

    if only:
        if only not in SUPPLIERS:
            raise ValueError(f"BI_ONLY_SUPPLIER 不在供应商清单中：{only}")
        return [only]

    if start_from:
        if start_from not in SUPPLIERS:
            raise ValueError(f"BI_START_FROM_SUPPLIER 不在供应商清单中：{start_from}")
        return SUPPLIERS[SUPPLIERS.index(start_from):]

    return list(SUPPLIERS)


def expected_report_names() -> list[str]:
    """返回实际下载顺序：每个地区只切换一次，接着下载左右两份报表。"""
    ordered = [step["name"] for step in EXPORT_PLAN[:3]]
    vendor_steps = [step for step in EXPORT_PLAN if "Vendor Rating" in step["name"]]
    for country in ORG_COUNTRIES:
        ordered.extend(f"{step['name']} - {country}" for step in vendor_steps)
    ordered.append("Market Claim Report")
    return ordered


def validate_environment() -> None:
    validate_suppliers(SUPPLIERS)
    if len(SUPPLIERS) != 92:
        raise RuntimeError(f"供应商清单应为 92 个，当前为 {len(SUPPLIERS)} 个")
    if not TESSERACT_CMD.is_file():
        raise FileNotFoundError(f"找不到 Tesseract：{TESSERACT_CMD}")
    if not DOWNLOAD_DIR.is_dir():
        raise FileNotFoundError(f"下载目录不存在：{DOWNLOAD_DIR}")

    required_images = [SUPPLIER_ANCHOR_IMAGE, *ANCHOR_IMAGES.values()]
    missing_images = [str(path) for path in required_images if not path.is_file()]
    if missing_images:
        raise FileNotFoundError("缺少 Power BI 图片定位文件：\n- " + "\n- ".join(missing_images))

    screen_width, screen_height = pyautogui.size()
    if (screen_width, screen_height) != (2560, 1440):
        print(
            f"警告：当前屏幕分辨率为 {screen_width}×{screen_height}，"
            "坐标按 2560×1440 校准，定位可能偏移。"
        )

    if len(expected_report_names()) != 10:
        raise RuntimeError("导出计划不是每个供应商 10 份，请检查 EXPORT_PLAN")


def ensure_edge_foreground(action: str) -> str:
    """任何粘贴和导出按键前确认 Power BI/Edge 仍在最前台。"""
    title = (pyautogui.getActiveWindowTitle() or "").strip()
    title_lower = title.lower()
    if "pycharm" in title_lower or "codex" in title_lower:
        raise ForegroundSafetyError(
            f"准备{action}时前台是 {title!r}，不是 Power BI；"
            "已停止键盘操作，防止供应商代码粘贴到程序中。"
        )
    if "power bi" not in title_lower and "microsoft edge" not in title_lower:
        raise ForegroundSafetyError(
            f"准备{action}时无法确认前台是 Edge/Power BI：{title!r}。"
            "请把 Power BI 窗口置于最前台后重新运行。"
        )
    return title


def safe_locate_center(image_path: Path | str, confidence: float = 0.75, region=None):
    try:
        return pyautogui.locateCenterOnScreen(
            str(image_path),
            confidence=confidence,
            region=region,
        )
    except (pyautogui.ImageNotFoundException, OSError):
        return None


def save_failure_screenshot(code: str, stage: str, region=None) -> Path | None:
    DEBUG_DIR.mkdir(parents=True, exist_ok=True)
    safe_stage = re.sub(r"[^A-Za-z0-9_-]+", "_", stage).strip("_") or "failure"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = DEBUG_DIR / f"{timestamp}_{code}_{safe_stage}.png"
    try:
        if region is None:
            region = SUPPLIER_DEBUG_REGION
        pyautogui.screenshot(str(path), region=region)
        print(f"    已保存失败截图：{path}")
        return path
    except Exception as exc:
        print(f"    保存失败截图时出错：{exc}")
        return None


def focus_page() -> None:
    pyautogui.click(*CLICK_BLANK_POS)
    time.sleep(0.25)


def go_top() -> object | None:
    """强制复位 Power BI 内部滚动容器，避免下个供应商无法输入。"""
    ensure_edge_foreground("把报表滚动到顶部")
    pyautogui.press("esc")
    time.sleep(0.2)
    focus_page()
    pyautogui.press("home")
    pyautogui.hotkey("ctrl", "home")
    time.sleep(0.35)

    pyautogui.moveTo(*CLICK_BLANK_POS)
    for _ in range(3):
        pyautogui.scroll(2500)
        time.sleep(0.25)

    pyautogui.press("home")
    time.sleep(0.8)
    anchor = safe_locate_center(SUPPLIER_ANCHOR_IMAGE, SUPPLIER_ANCHOR_CONFIDENCE)
    if anchor:
        print(f"    已回到顶部并识别到供应商筛选器：{anchor}")
    else:
        print("    已执行强制回顶部；未识别到筛选器图片，将使用备用坐标。")
    return anchor


def region_hash(region) -> str:
    image = pyautogui.screenshot(region=region)
    return hashlib.md5(image.tobytes()).hexdigest()


def get_kpi_hash() -> str:
    return region_hash(KPI_REGION)


def wait_bi_refresh_from_old(old_hash: str, timeout=BI_REFRESH_TIMEOUT, stable_need=3) -> bool:
    """等待指定区域先变化，再连续稳定，避免导出上一个供应商的数据。"""
    start = time.time()
    changed = False
    last_hash = None
    stable_count = 0

    while time.time() - start < timeout:
        time.sleep(0.7)
        current_hash = get_kpi_hash()
        if not changed:
            if current_hash != old_hash:
                changed = True
                last_hash = current_hash
                stable_count = 1
        elif current_hash == last_hash:
            stable_count += 1
            if stable_count >= stable_need:
                return True
        else:
            last_hash = current_hash
            stable_count = 1

    print("    等待 BI 刷新超时（未确认变化后稳定）。")
    return False


def wait_region_stable(region, timeout, stable_need=3, minimum_wait=2.5) -> bool:
    start = time.time()
    last_hash = None
    stable_count = 0
    while time.time() - start < timeout:
        time.sleep(0.8)
        current_hash = region_hash(region)
        if current_hash == last_hash:
            stable_count += 1
        else:
            last_hash = current_hash
            stable_count = 1
        if time.time() - start >= minimum_wait and stable_count >= stable_need:
            return True
    return False


def list_data_excels(folder: Path | str) -> set[str]:
    folder = str(folder)
    files = glob.glob(os.path.join(folder, "data*.xlsx"))
    files += glob.glob(os.path.join(folder, "data*.xls"))
    return set(files)


def wait_file_size_stable(path: str, timeout=15, stable_reads=3) -> bool:
    start = time.time()
    last_size = -1
    stable_count = 0
    while time.time() - start < timeout:
        try:
            size = os.path.getsize(path)
        except OSError:
            size = -1
        if size > 0 and size == last_size:
            stable_count += 1
            if stable_count >= stable_reads:
                return True
        else:
            stable_count = 0
            last_size = size
        time.sleep(0.5)
    return False


def wait_new_data_excel(before_set: set[str], timeout=DOWNLOAD_TIMEOUT) -> str | None:
    start = time.time()
    while time.time() - start < timeout:
        new_files = list(list_data_excels(DOWNLOAD_DIR) - before_set)
        if new_files:
            newest = max(new_files, key=os.path.getmtime)
            if wait_file_size_stable(newest):
                return newest
        time.sleep(0.5)
    return None


def safe_rename(src_path: str, supplier_code: str, report_name: str) -> Path:
    src = Path(src_path)
    destination = DOWNLOAD_DIR / f"{supplier_code} - {report_name}{src.suffix.lower()}"
    if not destination.exists():
        src.rename(destination)
        return destination

    copy_number = 2
    while True:
        destination = DOWNLOAD_DIR / (
            f"{supplier_code} - {report_name} ({copy_number}){src.suffix.lower()}"
        )
        if not destination.exists():
            src.rename(destination)
            return destination
        copy_number += 1


def normalize_ocr_text(text: str) -> str:
    text = text.upper()
    text = text.replace("O", "0").replace("Q", "0")
    text = text.replace("|", "I").replace("/", "").replace("\\", "")
    text = re.sub(r"^1TMD(?=\d)", "ITMD", text)
    text = re.sub(r"^1TV(?=\d)", "ITV", text)
    text = re.sub(r"^1TAP(?=\d)", "ITAP", text)
    text = re.sub(r"^1T(?=\d)", "IT", text)
    return text


def make_ocr_variants(image: Image.Image) -> tuple[Image.Image, Image.Image]:
    gray = ImageOps.grayscale(image)
    width, height = gray.size
    enlarged = gray.resize((width * 3, height * 3), Image.Resampling.LANCZOS)
    contrasted = ImageOps.autocontrast(enlarged)
    thresholded = contrasted.point(lambda pixel: 255 if pixel > 150 else 0)
    return contrasted, thresholded


def _ocr_chars_equivalent(expected: str, observed: str) -> bool:
    if expected == observed:
        return True
    return any(expected in group and observed in group for group in OCR_EQUIVALENT_GROUPS)


def _ocr_sequence_matches(target: str, candidate: str, max_literal_differences=2) -> bool:
    if len(target) != len(candidate):
        return False
    literal_differences = 0
    for expected, observed in zip(target, candidate):
        if expected == observed:
            continue
        if not _ocr_chars_equivalent(expected, observed):
            return False
        literal_differences += 1
        if literal_differences > max_literal_differences:
            return False
    return True


def _find_target_in_ocr_token(raw_token: str, target_code: str) -> int | None:
    """识别目标代码；兼容开头圆圈和 VN 短代码被多读 1～2 个零形字符。"""
    token = re.sub(r"[^A-Z0-9]", "", raw_token.upper())
    target = re.sub(r"[^A-Z0-9]", "", target_code.upper())
    if not target or len(token) < len(target):
        return None

    max_start = min(2, len(token) - len(target))
    for start in range(max_start + 1):
        candidate = token[start:start + len(target)]
        if _ocr_sequence_matches(target, candidate):
            return start

        if target.startswith("VN"):
            for extra_count in (1, 2):
                candidate_length = len(target) + extra_count
                if len(token) < start + candidate_length:
                    continue
                candidate_with_extra = token[start:start + candidate_length]
                eligible_indexes = [
                    index
                    for index, char in enumerate(candidate_with_extra)
                    if index <= 5 and char in "O0CQ"
                ]
                for delete_indexes in combinations(eligible_indexes, extra_count):
                    delete_set = set(delete_indexes)
                    without_extra = "".join(
                        char
                        for index, char in enumerate(candidate_with_extra)
                        if index not in delete_set
                    )
                    if _ocr_sequence_matches(target, without_extra):
                        return start
    return None


def ocr_supplier_row(region=SUPPLIER_FIRST_ROW_REGION, target_code: str | None = None):
    """识别供应商下拉第一行，并返回实际代码文字的屏幕点击坐标。"""
    image = pyautogui.screenshot(region=region)
    config = "--oem 3 --psm 7 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789- "
    raw_texts: list[str] = []
    codes: set[str] = set()
    positions: dict[str, tuple[int, int]] = {}
    scale = 3

    for variant in make_ocr_variants(image):
        data = pytesseract.image_to_data(variant, config=config, output_type=Output.DICT)
        tokens = [text.strip() for text in data["text"] if text.strip()]
        raw = " ".join(tokens)
        raw_texts.append(raw)

        normalized = normalize_ocr_text(raw)
        compact = re.sub(r"\s+", "", normalized)
        codes.update(SUPPLIER_FIND_REGEX.findall(compact))

        for index, raw_token in enumerate(data["text"]):
            token = normalize_ocr_text(raw_token.strip())
            token_compact = re.sub(r"\s+", "", token)
            token_codes = SUPPLIER_FIND_REGEX.findall(token_compact)
            target_start = (
                _find_target_in_ocr_token(token_compact, target_code)
                if target_code else None
            )
            if not token_codes and target_start is None:
                continue

            left = data["left"][index] / scale
            top = data["top"][index] / scale
            width = data["width"][index] / scale
            height = data["height"][index] / scale
            click_x = region[0] + left + min(width / 2, 65)
            click_y = region[1] + top + height / 2

            for found_code in token_codes:
                positions.setdefault(found_code, (round(click_x), round(click_y)))
            if target_start is not None and target_code:
                codes.add(target_code)
                positions.setdefault(target_code, (round(click_x), round(click_y)))

    return raw_texts, codes, positions


def paste_supplier_code_verified(code: str) -> None:
    ensure_edge_foreground(f"粘贴供应商 {code}")
    pyautogui.click(*SUPPLIER_SEARCHBOX_POS)
    time.sleep(0.2)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("backspace")
    time.sleep(0.15)
    pyperclip.copy(code)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(0.7)
    print(f"    已向搜索框粘贴：{code}（等待下拉结果 OCR 确认）")


def wait_supplier_match_ocr(
    target_code: str,
    timeout=SUPPLIER_MATCH_TIMEOUT,
    stable_need=SUPPLIER_STABLE_READS,
):
    start = time.time()
    stable_count = 0
    miss_count = 0
    last_position = None

    while time.time() - start < timeout:
        time.sleep(SUPPLIER_MATCH_POLL)
        raw_texts, codes, positions = ocr_supplier_row(target_code=target_code)
        print(f"    OCR={raw_texts!r} | codes={sorted(codes)} | target={target_code}")
        if target_code in codes:
            stable_count += 1
            miss_count = 0
            last_position = positions.get(target_code, SUPPLIER_FIRST_ROW_POS)
            if stable_count >= stable_need:
                print(f"    OCR 连续 {stable_count} 次匹配，点击坐标：{last_position}")
                return last_position
        else:
            stable_count = 0
            miss_count += 1

        if miss_count >= 4:
            print("    连续 4 次未识别到目标，重新聚焦搜索框并粘贴。")
            paste_supplier_code_verified(target_code)
            miss_count = 0
    return None


def open_supplier_dropdown() -> None:
    ensure_edge_foreground("打开供应商筛选器")
    pyautogui.press("esc")
    time.sleep(0.2)
    anchor = safe_locate_center(SUPPLIER_ANCHOR_IMAGE, SUPPLIER_ANCHOR_CONFIDENCE)
    if anchor:
        pyautogui.click(anchor.x, anchor.y)
    else:
        print("    未识别到供应商筛选器图片，使用备用坐标。")
        pyautogui.click(*SUPPLIER_ANCHOR_FALLBACK_POS)
    time.sleep(SUPPLIER_OPEN_WAIT)


def clear_selection() -> None:
    ensure_edge_foreground("清除当前供应商")
    pyautogui.click(*SUPPLIER_CLEAR_BTN_POS)
    time.sleep(0.8)
    print("    已执行清除当前供应商选择。")


def verify_selected_supplier(code: str) -> bool:
    """重新打开筛选器，确认选中的代码确实是目标供应商。"""
    open_supplier_dropdown()
    position = wait_supplier_match_ocr(
        code,
        timeout=SUPPLIER_VERIFY_TIMEOUT,
        stable_need=1,
    )
    pyautogui.press("esc")
    time.sleep(0.2)
    focus_page()
    if position:
        print(f"    已确认当前供应商：{code}")
        return True
    print(f"    未能确认当前供应商：{code}")
    return False


def select_supplier_once(code: str):
    ensure_edge_foreground(f"开始选择供应商 {code}")
    open_supplier_dropdown()
    clear_selection()
    open_supplier_dropdown()
    paste_supplier_code_verified(code)

    match_position = wait_supplier_match_ocr(code)
    if not match_position:
        return None, "result_not_matched"

    before_click_hash = get_kpi_hash()
    ensure_edge_foreground(f"点击供应商结果 {code}")
    print(f"    点击屏幕上显示的供应商代码：{match_position}")
    pyautogui.click(*match_position)
    time.sleep(1.0)
    focus_page()

    if not verify_selected_supplier(code):
        return None, "selection_not_verified"
    return before_click_hash, None


def select_supplier_by_anchor(code: str) -> str:
    print(f"➡️ 切换供应商：{code}")
    print("    切换前复位报表位置...")
    go_top()
    last_stage = "unknown"

    for attempt in range(1, SUPPLIER_SELECT_RETRY + 1):
        print(f"    供应商切换尝试 {attempt}/{SUPPLIER_SELECT_RETRY}")
        try:
            before_hash, last_stage = select_supplier_once(code)
            if before_hash:
                return before_hash
            save_failure_screenshot(code, last_stage)
        except (pyautogui.FailSafeException, ForegroundSafetyError):
            raise
        except Exception as exc:
            last_stage = f"supplier_select_{type(exc).__name__}"
            print(f"    本次供应商切换出错：{exc}")
            save_failure_screenshot(code, last_stage)

        pyautogui.press("esc")
        time.sleep(1.2)

    raise RuntimeError(f"供应商 {code} 切换失败，最后失败阶段：{last_stage}")


def _bounded_region(left, top, width, height):
    screen_width, screen_height = pyautogui.size()
    left = max(0, min(int(left), screen_width - 1))
    top = max(0, min(int(top), screen_height - 1))
    width = max(1, min(int(width), screen_width - left))
    height = max(1, min(int(height), screen_height - top))
    return left, top, width, height


def ocr_screen_words(region=None, scale=2) -> list[dict[str, float | str]]:
    if region is None:
        screen_width, screen_height = pyautogui.size()
        region = (0, 0, screen_width, screen_height)
    region = _bounded_region(*region)
    origin_x, origin_y, _, _ = region

    image = pyautogui.screenshot(region=region)
    gray = ImageOps.autocontrast(ImageOps.grayscale(image))
    width, height = gray.size
    enlarged = gray.resize((width * scale, height * scale), Image.Resampling.LANCZOS)
    data = pytesseract.image_to_data(
        enlarged,
        config="--oem 3 --psm 11",
        output_type=Output.DICT,
    )

    words: list[dict[str, float | str]] = []
    for index, raw_text in enumerate(data["text"]):
        text = raw_text.strip()
        if not text:
            continue
        try:
            confidence = float(data["conf"][index])
        except (TypeError, ValueError):
            confidence = -1
        if confidence < 20:
            continue

        left = origin_x + data["left"][index] / scale
        top = origin_y + data["top"][index] / scale
        word_width = data["width"][index] / scale
        word_height = data["height"][index] / scale
        normalized = re.sub(r"[^A-Z0-9]+", "", text.upper())
        words.append({
            "text": text,
            "normalized": normalized,
            "left": left,
            "top": top,
            "width": word_width,
            "height": word_height,
            "center_x": left + word_width / 2,
            "center_y": top + word_height / 2,
            "right": left + word_width,
            "bottom": top + word_height,
        })
    return words


def locate_exact_ocr_text(target: str, region, min_center_y=None):
    target_normalized = re.sub(r"[^A-Z0-9]+", "", target.upper())
    matches = []
    for word in ocr_screen_words(region):
        if word["normalized"] != target_normalized:
            continue
        if min_center_y is not None and word["center_y"] < min_center_y:
            continue
        matches.append(word)
    return min(matches, key=lambda word: word["center_y"], default=None)


def wait_exact_ocr_text(target: str, region, timeout, min_center_y=None):
    start = time.time()
    while time.time() - start < timeout:
        match = locate_exact_ocr_text(target, region, min_center_y=min_center_y)
        if match:
            return match
        time.sleep(0.6)
    return None


def locate_org_country_header(vendor_anchor):
    words = ocr_screen_words()
    candidates: list[dict] = []

    for word in words:
        if word["normalized"] in {"ORGCOUNTRY", "0RGCOUNTRY"}:
            candidates.append(word.copy())

    org_words = [word for word in words if word["normalized"] in {"ORG", "0RG"}]
    country_words = [word for word in words if word["normalized"] == "COUNTRY"]
    for org_word in org_words:
        for country_word in country_words:
            same_line = abs(org_word["center_y"] - country_word["center_y"]) <= 22
            gap = country_word["left"] - org_word["right"]
            if not same_line or not -5 <= gap <= 90:
                continue
            left = min(org_word["left"], country_word["left"])
            top = min(org_word["top"], country_word["top"])
            right = max(org_word["right"], country_word["right"])
            bottom = max(org_word["bottom"], country_word["bottom"])
            candidates.append({
                "text": f"{org_word['text']} {country_word['text']}",
                "normalized": "ORGCOUNTRY",
                "left": left,
                "top": top,
                "width": right - left,
                "height": bottom - top,
                "center_x": (left + right) / 2,
                "center_y": (top + bottom) / 2,
                "right": right,
                "bottom": bottom,
            })

    if not candidates:
        return None
    return min(
        candidates,
        key=lambda item: (
            (item["center_x"] - vendor_anchor.x) ** 2
            + (item["center_y"] - vendor_anchor.y) ** 2
        ),
    )


def vendor_rating_refresh_region(vendor_anchor):
    screen_width, screen_height = pyautogui.size()
    top = max(100, int(vendor_anchor.y + 55))
    return _bounded_region(
        350,
        top,
        screen_width - 370,
        min(480, screen_height - top - 20),
    )


def select_org_country(country: str, vendor_anchor, supplier_code: str) -> bool:
    """选择一个地区；成功后调用方连续下载左右两份 Vendor Rating。"""
    for attempt in range(1, ORG_COUNTRY_SELECT_RETRY + 1):
        print(f"    地区切换尝试 {attempt}/{ORG_COUNTRY_SELECT_RETRY}：{country}")
        try:
            ensure_edge_foreground(f"选择 Org. Country={country}")
            header = locate_org_country_header(vendor_anchor)
            if not header:
                print("    未通过 OCR 找到 Org. Country 标题。")
                save_failure_screenshot(supplier_code, f"country_{country}_header_not_found")
                time.sleep(0.8)
                continue

            refresh_region = vendor_rating_refresh_region(vendor_anchor)
            dropdown_x = round(header["center_x"])
            dropdown_y = round(header["bottom"] + 34)
            pyautogui.click(dropdown_x, dropdown_y)
            time.sleep(0.7)

            options_region = _bounded_region(
                header["left"] - 30,
                header["bottom"] + 8,
                max(250, header["width"] + 130),
                245,
            )
            option = wait_exact_ocr_text(
                country,
                options_region,
                timeout=ORG_COUNTRY_FIND_TIMEOUT,
                min_center_y=header["bottom"] + 55,
            )
            if not option:
                print(f"    下拉列表中未识别到 {country}。")
                save_failure_screenshot(
                    supplier_code,
                    f"country_{country}_option_not_found",
                    region=options_region,
                )
                pyautogui.press("esc")
                time.sleep(0.8)
                continue

            ensure_edge_foreground(f"点击 Org. Country={country}")
            pyautogui.click(round(option["center_x"]), round(option["center_y"]))
            time.sleep(0.8)

            selected_region = _bounded_region(
                header["left"] - 30,
                header["bottom"] + 7,
                max(250, header["width"] + 130),
                52,
            )
            selected = wait_exact_ocr_text(
                country,
                selected_region,
                timeout=ORG_COUNTRY_FIND_TIMEOUT,
            )
            if not selected:
                print(f"    点击后未能确认当前地区为 {country}。")
                save_failure_screenshot(
                    supplier_code,
                    f"country_{country}_selection_not_verified",
                    region=selected_region,
                )
                pyautogui.press("esc")
                time.sleep(0.8)
                continue

            pyautogui.moveTo(*CLICK_BLANK_POS)
            if not wait_region_stable(
                refresh_region,
                timeout=ORG_COUNTRY_REFRESH_TIMEOUT,
                stable_need=ORG_COUNTRY_STABLE_READS,
            ):
                print(f"    地区 {country} 数据区域稳定检测超时。")
                save_failure_screenshot(supplier_code, f"country_{country}_refresh_timeout")
                continue

            print(f"    已选择并确认 Org. Country={country}。")
            return True
        except (pyautogui.FailSafeException, ForegroundSafetyError):
            raise
        except Exception as exc:
            print(f"    地区 {country} 切换出错：{exc}")
            save_failure_screenshot(supplier_code, f"country_{country}_{type(exc).__name__}")
            pyautogui.press("esc")
            time.sleep(0.8)
    return False


def scroll_until_anchor(image_path: Path | str):
    ensure_edge_foreground("查找报表")
    pyautogui.press("esc")
    time.sleep(0.15)
    focus_page()
    pyautogui.press("home")
    time.sleep(0.9)
    for _ in range(MAX_SCROLLS):
        position = safe_locate_center(image_path, CONFIDENCE)
        if position:
            return position
        pyautogui.scroll(SCROLL_STEP)
        time.sleep(0.55)
    return None


def move_offset_and_click(point, dx: int, dy: int, extra_up: int):
    anchor_x, anchor_y = point.x, point.y
    x = anchor_x + dx
    y = anchor_y + dy
    pyautogui.moveTo(anchor_x, anchor_y, duration=0.25)
    time.sleep(0.15)
    pyautogui.moveTo(x, y, duration=0.25)
    time.sleep(0.12)
    if extra_up:
        y -= extra_up
        pyautogui.moveTo(x, y, duration=0.15)
        time.sleep(0.08)
    pyautogui.click(x, y)
    return round(x), round(y)


def export_data_via_keyboard(down_times: int, pause=DOWN_PAUSE) -> None:
    ensure_edge_foreground("操作导出菜单")
    time.sleep(MENU_OPEN_WAIT)
    for _ in range(down_times):
        pyautogui.press("down")
        time.sleep(pause)
    pyautogui.press("enter")


def export_excel_with_tabs() -> None:
    ensure_edge_foreground("确认 Excel 导出")
    time.sleep(0.6)
    pyautogui.press("tab")
    time.sleep(0.1)
    pyautogui.press("tab")
    time.sleep(0.1)
    pyautogui.press("tab")
    time.sleep(0.1)
    pyautogui.press("right")
    time.sleep(0.1)
    pyautogui.press("tab")
    time.sleep(0.1)
    pyautogui.press("tab")
    time.sleep(0.1)
    pyautogui.press("enter")


def cleanup_after_export() -> None:
    time.sleep(AFTER_EXPORT_WAIT)
    ensure_edge_foreground("关闭导出窗口")
    pyautogui.press("esc")
    time.sleep(0.15)
    focus_page()


def export_one_report(supplier_code: str, step: dict, output_report_name: str) -> bool:
    anchor_key = "Vendor Rating" if "Vendor Rating" in step["name"] else step["name"]
    image_path = ANCHOR_IMAGES[anchor_key]
    position = scroll_until_anchor(image_path)
    if not position:
        print(f"    未找到报表锚点：{anchor_key}，已跳过。")
        save_failure_screenshot(supplier_code, f"anchor_{output_report_name}_not_found")
        return False

    before = list_data_excels(DOWNLOAD_DIR)
    ensure_edge_foreground(f"打开 {output_report_name} 导出菜单")
    target = move_offset_and_click(
        position,
        step["dx"],
        step["dy"],
        step["extra_up"],
    )
    print(f"    已点击三点菜单：{target}")

    export_data_via_keyboard(step["down_times"])
    time.sleep(EXPORT_DIALOG_WAIT)
    export_excel_with_tabs()
    print("    等待下载完成...")

    new_file = wait_new_data_excel(before, timeout=DOWNLOAD_TIMEOUT)
    if not new_file:
        print("    未检测到新下载文件。")
        save_failure_screenshot(supplier_code, f"download_{output_report_name}_timeout")
        cleanup_after_export()
        return False

    final_path = safe_rename(new_file, supplier_code, output_report_name)
    print(f"    已下载并重命名：{final_path.name}")
    cleanup_after_export()
    return True


def run() -> None:
    validate_environment()
    suppliers = active_suppliers()
    report_names = expected_report_names()

    print("3 秒后开始（Power BI 全量下载 v8.0，独立单文件版）")
    print(f"下载目录：{DOWNLOAD_DIR}")
    print(f"本次供应商数量：{len(suppliers)}")
    print(f"每个供应商：{len(report_names)} 份报表")
    print(f"Vendor Rating 地区：{', '.join(ORG_COUNTRIES)}")
    print("每选择一个地区，将连续下载左右两份 Vendor Rating 报表。")

    if "--check" in sys.argv:
        print("\n配置检查通过。实际下载顺序：")
        for index, name in enumerate(report_names, start=1):
            print(f"{index:>2}. {name}")
        return

    print("请在倒计时内将 Microsoft Edge 的 Power BI 页面置于最前台。")
    time.sleep(3)
    ensure_edge_foreground("开始自动化")

    vendor_steps = [step for step in EXPORT_PLAN if "Vendor Rating" in step["name"]]
    run_failures: list[str] = []
    completed_suppliers = 0
    stopped_for_safety = False

    for supplier_index, supplier_code in enumerate(suppliers, start=1):
        print("\n" + "=" * 50)
        print(f"供应商 [{supplier_index}/{len(suppliers)}]：{supplier_code}")
        print("=" * 50)

        try:
            before_click_hash = select_supplier_by_anchor(supplier_code)
            print("等待 BI 刷新完成（点击后变化→稳定）...")
            if not wait_bi_refresh_from_old(before_click_hash):
                save_failure_screenshot(supplier_code, "bi_refresh_timeout")
                raise RuntimeError("BI 刷新未确认，为避免下载上一个供应商数据，停止本供应商导出")

            exported_count = 0
            export_index = 0
            vendor_group_done = False

            for step in EXPORT_PLAN:
                report_name = step["name"]
                is_vendor_rating = "Vendor Rating" in report_name

                if not is_vendor_rating:
                    export_index += 1
                    print(
                        f"\n[{export_index}/{len(report_names)}] 导出："
                        f"{supplier_code} - {report_name}"
                    )
                    if export_one_report(supplier_code, step, report_name):
                        exported_count += 1
                    else:
                        run_failures.append(f"{supplier_code} - {report_name}")
                    continue

                if vendor_group_done:
                    continue
                vendor_group_done = True

                for country in ORG_COUNTRIES:
                    print(f"\n选择 Org. Country={country}，随后连续导出 2 份报表...")
                    vendor_anchor = scroll_until_anchor(ANCHOR_IMAGES["Vendor Rating"])
                    if not vendor_anchor:
                        print("    未找到 Vendor Rating 锚点，跳过该地区的两份报表。")
                        for vendor_step in vendor_steps:
                            output_name = f"{vendor_step['name']} - {country}"
                            run_failures.append(f"{supplier_code} - {output_name}")
                            export_index += 1
                        continue

                    if not select_org_country(country, vendor_anchor, supplier_code):
                        print(f"    Org. Country={country} 选择失败，跳过该地区的两份报表。")
                        for vendor_step in vendor_steps:
                            output_name = f"{vendor_step['name']} - {country}"
                            run_failures.append(f"{supplier_code} - {output_name}")
                            export_index += 1
                        continue

                    for vendor_step in vendor_steps:
                        output_name = f"{vendor_step['name']} - {country}"
                        export_index += 1
                        print(
                            f"\n[{export_index}/{len(report_names)}] 导出："
                            f"{supplier_code} - {output_name}"
                        )
                        if export_one_report(supplier_code, vendor_step, output_name):
                            exported_count += 1
                        else:
                            run_failures.append(f"{supplier_code} - {output_name}")

            print(
                f"\n供应商 {supplier_code} 流程结束："
                f"成功导出 {exported_count}/{len(report_names)} 份。"
            )
            completed_suppliers += 1
            go_top()

        except pyautogui.FailSafeException:
            print("触发 FAILSAFE，自动化停止。")
            stopped_for_safety = True
            break
        except ForegroundSafetyError as exc:
            print(f"安全停止：{exc}")
            run_failures.append(f"{supplier_code} - 前台窗口安全停止")
            stopped_for_safety = True
            break
        except Exception as exc:
            print(f"供应商 {supplier_code} 流程异常，跳到下一个：{exc}")
            run_failures.append(f"{supplier_code} - 整体流程异常：{exc}")
            save_failure_screenshot(supplier_code, f"supplier_{type(exc).__name__}")
            try:
                ensure_edge_foreground("异常恢复")
                pyautogui.press("esc")
                focus_page()
                go_top()
            except ForegroundSafetyError as safety_exc:
                print(f"安全停止：{safety_exc}")
                stopped_for_safety = True
                break

    print("\n" + "=" * 50)
    print("本次自动化结束")
    print(f"完整跑完流程的供应商：{completed_suppliers}/{len(suppliers)}")
    if stopped_for_safety:
        print("本次因 FAILSAFE 或前台窗口变化而提前停止。")
    if run_failures:
        print(f"失败/未确认项目：{len(run_failures)}")
        for item in run_failures:
            print(f"- {item}")
    else:
        print("未记录失败项目。")


if __name__ == "__main__":
    run()
