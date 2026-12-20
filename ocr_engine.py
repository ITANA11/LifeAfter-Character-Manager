# -*- coding: utf-8 -*-
"""
快速 OCR 引擎（无需框选区域）。

后端优先级：
  1. rapidocr_onnxruntime  —— PP-OCRv5 轻量模型，初始化 <1s，CPU 推理快，精度高
  2. winocr (Windows.Media.Ocr) —— 系统自带，零模型
  3. easyocr               —— 旧引擎兜底

定位策略（find_number）：
  * 先整窗识别，再用「文字标签 + 位置」筛选目标数字
      - 金条：找“金条/信用点”等标签右侧或下方的数字
      - 周积分：找“周积分/积分”标签右侧或下方的数字
  * 找不到标签时退回几何先验（金条偏右上、积分偏右侧），
    并按分辨率归一化，因此任意窗口尺寸都适用。
  * 自动过滤时间、日期、百分比等干扰项。
"""

import logging
import re

import numpy as np

logger = logging.getLogger("ocr_engine")

# ---------------------------------------------------------------- 文本解析

# 同一串里可能出现的数字
_NUM_TOKEN = re.compile(r"\d[\d,，.．\s]*\d|\d")

# 形如 12,345 / 12.345 / 12 345 统一视为千分位
_THOUSANDS = re.compile(r"^\d{1,3}(?:[,，.．\s]\d{3})+$")

# 中文数量级
_UNITS = {"万": 10000, "萬": 10000, "亿": 100000000, "億": 100000000}

# OCR 常见字符混淆（只在数字语境下替换）
_CHAR_MAP = str.maketrans({
    "O": "0", "o": "0", "〇": "0", "○": "0", "D": "0",
    "I": "1", "l": "1", "|": "1", "!": "1",
    "B": "8", "S": "5", "Z": "2", "z": "2",
    "G": "6", "q": "9", "g": "9",
})

# 干扰项
_TIME_RE = re.compile(r"\d{1,2}\s*[:：]\s*\d{2}")
_DATE_RE = re.compile(r"\d{1,4}\s*[年月日/]\s*\d|\d{1,2}:\d{2}:\d{2}")
_NOISE_WORDS = ("级", "級", "lv", "LV", "Lv", "％", "%", "倍", "秒", "分", "时", "小時", "小时", "第", "层", "層", "号", "號")

LABEL_GOLD = ("金条", "金條", "信用点", "信用點", "金幣", "金币")
LABEL_SCORE = ("周积分", "周積分", "积分", "積分")


class OcrItem:
    """一条识别结果。坐标基于输入图像像素。"""

    __slots__ = ("text", "score", "x1", "y1", "x2", "y2")

    def __init__(self, text, score, x1, y1, x2, y2):
        self.text = str(text or "")
        self.score = float(score or 0.0)
        self.x1 = float(x1)
        self.y1 = float(y1)
        self.x2 = float(x2)
        self.y2 = float(y2)

    @property
    def cx(self):
        return (self.x1 + self.x2) / 2.0

    @property
    def cy(self):
        return (self.y1 + self.y2) / 2.0

    @property
    def w(self):
        return max(1.0, self.x2 - self.x1)

    @property
    def h(self):
        return max(1.0, self.y2 - self.y1)

    def rect(self):
        return [int(self.x1), int(self.y1), int(self.x2), int(self.y2)]

    def __repr__(self):
        return "OcrItem(%r, %.2f, %s)" % (self.text, self.score, self.rect())


def parse_number(text):
    """把一条 OCR 文本转成整数。无法解析返回 None。"""
    if not text:
        return None
    raw = str(text).strip()
    if not raw:
        return None
    if _TIME_RE.search(raw) or _DATE_RE.search(raw):
        return None

    # 中文数字与数量级：只处理带 万/亿 的阿拉伯数字
    unit = None
    for u, mul in _UNITS.items():
        if u in raw:
            unit = mul
            raw = raw.replace(u, " ")
            break

    cleaned = raw.translate(_CHAR_MAP)
    matches = _NUM_TOKEN.findall(cleaned)
    if not matches:
        return None

    # 取最长的一段作为数字主体（通常也是最主要的数值）
    token = max(matches, key=lambda s: len(s.strip()))
    token = token.strip()
    if not token:
        return None

    # 至少两位数字，避免把 UI 角标当成数值
    digit_count = sum(ch.isdigit() for ch in token)
    if digit_count < 2:
        return None

    # 归一化：去掉所有空格（含 "45, 678" 这种分隔符后的空格）
    token = re.sub(r"\s+", "", token)
    if _THOUSANDS.match(token):
        token = re.sub(r"[,，.．\s]", "", token)
    else:
        token = token.rstrip(".,，．")

    try:
        value = float(token)
    except ValueError:
        return None

    if unit:
        value *= unit
    return int(round(value))


# ---------------------------------------------------------------- 引擎


class FastOCREngine:
    def __init__(self, model_dir=None):
        self.kind = "none"
        self._eng = None
        self.model_dir = model_dir
        self._init_backend()
        self.available = self._eng is not None

    # -- 初始化 --------------------------------------------------
    def _init_backend(self):
        try:
            from rapidocr_onnxruntime import RapidOCR

            self._eng = RapidOCR()
            self.kind = "rapidocr"
            logger.info("OCR 后端: rapidocr_onnxruntime")
            return
        except Exception as exc:
            logger.warning("rapidocr 不可用: %s", exc)

        try:
            import winocr
            from PIL import Image

            if not hasattr(winocr, "recognize_pil"):
                raise RuntimeError("winocr 版本不支持 recognize_pil")
            self._eng = winocr
            self.kind = "winocr"
            logger.info("OCR 后端: winocr (Windows.Media.Ocr)")
            return
        except Exception as exc:
            logger.warning("winocr 不可用: %s", exc)

        try:
            import easyocr

            self._eng = easyocr.Reader(
                ["ch_sim", "en"], gpu=False,
                model_storage_directory=self.model_dir,
                recog_network="zh_sim_g2",
            )
            self.kind = "easyocr"
            logger.info("OCR 后端: easyocr (兜底)")
            return
        except Exception as exc:
            logger.error("所有 OCR 后端均不可用: %s", exc)
            self._eng = None

    # -- 图像转换 ------------------------------------------------
    @staticmethod
    def to_bgr(image):
        if isinstance(image, np.ndarray):
            arr = image
            if arr.ndim == 2:
                return np.stack([arr] * 3, axis=-1)
            if arr.shape[2] == 4:
                arr = arr[:, :, :3]
            return np.ascontiguousarray(arr)
        from PIL import Image  # noqa: F401

        rgb = np.array(image.convert("RGB"))
        return np.ascontiguousarray(rgb[:, :, ::-1])

    # -- 识别 ----------------------------------------------------
    def read(self, image):
        """返回 OcrItem 列表。"""
        if not self.available:
            return []
        arr = self.to_bgr(image)
        try:
            if self.kind == "rapidocr":
                return self._read_rapid(arr)
            if self.kind == "winocr":
                return self._read_winocr(arr)
            if self.kind == "easyocr":
                return self._read_easyocr(arr)
        except Exception as exc:
            logger.warning("OCR 识别异常: %s", exc)
        return []

    def _read_rapid(self, arr):
        result, _elapse = self._eng(arr)
        items = []
        for box, text, score in (result or []):
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            items.append(OcrItem(text, score, min(xs), min(ys), max(xs), max(ys)))
        return items

    def _read_easyocr(self, arr):
        result = self._eng.readtext(arr, detail=1)
        items = []
        for box, text, score in (result or []):
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            items.append(OcrItem(text, score, min(xs), min(ys), max(xs), max(ys)))
        return items

    def _read_winocr(self, arr):
        from PIL import Image

        img = Image.fromarray(arr[:, :, ::-1])
        data = self._eng.recognize_pil_sync(img, "zh-Hans")
        items = []
        for line in getattr(data, "lines", []) or []:
            words = getattr(line, "words", []) or []
            if not words:
                continue
            xs, ys = [], []
            for word in words:
                r = word.bounding_rect
                xs.extend([r.x, r.x + r.width])
                ys.extend([r.y, r.y + r.height])
            items.append(OcrItem(line.text, 0.9, min(xs), min(ys), max(xs), max(ys)))
        return items

    # -- 单个裁剪块取数 -----------------------------------------
    def read_number(self, image):
        """对已裁剪的小图取数（无标签、无位置约束）。"""
        arr = self.to_bgr(image)
        # 小图放大后再识别，显著提升低分辨率下的数字准确率
        if arr.shape[0] < 140 or arr.shape[1] < 220:
            import cv2

            arr = cv2.resize(arr, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
        items = self.read(arr)
        if not items:
            return None

        best = None
        for text, score in self._merge_rows(items):
            value = parse_number(text)
            if value is None:
                continue
            digits = len(str(abs(value)))
            key = score + digits * 0.5
            if best is None or key > best[0]:
                best = (key, value)
        if best is not None:
            return best[1]

        # 同行合并失败时退回逐条解析
        for it in items:
            value = parse_number(it.text)
            if value is None:
                continue
            key = it.score + len(str(abs(value))) * 0.5
            if best is None or key > best[0]:
                best = (key, value)
        return best[1] if best else None

    @staticmethod
    def _merge_rows(items):
        """把同一行里相邻的文字块拼起来，修复数字被切分的问题。"""
        rows = []
        for it in sorted(items, key=lambda x: (x.cy, x.x1)):
            placed = False
            for row in rows:
                if abs(it.cy - row["cy"]) <= max(it.h, row["h"]) * 0.7:
                    row["items"].append(it)
                    row["cy"] = (row["cy"] + it.cy) / 2.0
                    row["h"] = max(row["h"], it.h)
                    placed = True
                    break
            if not placed:
                rows.append({"cy": it.cy, "h": it.h, "items": [it]})

        merged = []
        for row in rows:
            parts = sorted(row["items"], key=lambda x: x.x1)
            buf = []
            prev = None
            for it in parts:
                if prev is not None:
                    gap = it.x1 - prev.x2
                    prev_tail = prev.text.rstrip()[-1:] if prev.text.strip() else ""
                    if gap > row["h"] * 3.0 and prev_tail not in ",，.．":
                        merged.append((" ".join(buf), prev.score))
                        buf = []
                buf.append(it.text)
                prev = it
            if buf:
                merged.append((" ".join(buf), prev.score))
        return merged

    # -- 自动定位 ------------------------------------------------
    def find_number(self, image, kind="gold", max_side=1600):
        """
        整图识别并定位目标数值。
        返回 (value, rect, debug_items)；rect 为目标文本的外接框（原图坐标）。
        """
        arr = self.to_bgr(image)
        src_h, src_w = arr.shape[:2]
        scale = 1.0
        work = arr
        if max_side and max(src_h, src_w) > max_side:
            scale = max_side / float(max(src_h, src_w))
            work = self._resize(arr, scale)
        items = self.read(work)
        if not items:
            return None, None, []

        h, w = work.shape[:2]
        labels = LABEL_GOLD if kind == "gold" else LABEL_SCORE

        label_items = [it for it in items if any(lb in it.text for lb in labels)]
        candidates = []
        for it in items:
            if any(lb in it.text for lb in labels):
                continue
            value = parse_number(it.text)
            if value is None:
                continue
            candidates.append((self._score(it, value, items, label_items, kind, w, h), it, value))
        if not candidates:
            return None, None, items

        candidates.sort(key=lambda x: x[0], reverse=True)
        _score, best_item, best_value = candidates[0]

        rect = best_item.rect()
        if scale != 1.0:
            rect = [int(v / scale) for v in rect]
        return best_value, rect, items

    @staticmethod
    def _resize(arr, scale):
        import cv2

        return cv2.resize(arr, (0, 0), fx=scale, fy=scale, interpolation=cv2.INTER_AREA)

    @staticmethod
    def _score(item, value, items, label_items, kind, w, h):
        score = item.score * 6.0
        digits = len(str(abs(value)))
        score += min(digits, 8) * 0.6

        text = item.text
        if any(word in text for word in _NOISE_WORDS):
            score -= 5.0

        if label_items:
            # 找最近的标签
            best = None
            for lb in label_items:
                dx = item.cx - lb.cx
                dy = item.cy - lb.cy
                dist = (dx * dx + dy * dy) ** 0.5 / max(lb.h, 8.0)
                if best is None or dist < best[0]:
                    best = (dist, dx, dy, lb)
            if best:
                dist, dx, dy, lb = best
                same_row = abs(dy) < max(lb.h, item.h) * 0.9
                right_of = item.x1 >= lb.x2 - lb.w * 0.15
                if same_row and right_of and dist < 8:
                    score += 8.0          # 标签右侧同行
                elif 0 <= dy <= lb.h * 2.6 and abs(dx) < lb.w * 3.5:
                    score += 5.0          # 标签正下方
                elif dist < 4:
                    score += 2.0
                else:
                    score -= 4.0
        else:
            nx = item.cx / float(w)
            ny = item.cy / float(h)
            if kind == "gold":
                if nx > 0.5 and ny < 0.55:
                    score += 4.0
                elif ny < 0.35:
                    score += 1.5
            else:
                if nx > 0.4 and ny < 0.75:
                    score += 3.0
                elif nx > 0.4:
                    score += 1.0
            score += (1.0 - ny) * 1.5

        # 数值过小且位数少，通常是 UI 角标
        if value < 10 and digits <= 1:
            score -= 2.0
        return score
