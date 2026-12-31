
from __future__ import annotations

import os
# Giam loi backend OBSENSOR tren Windows/OpenCV khi mo webcam bang index.
# Phai dat bien moi truong truoc khi import cv2.
os.environ.setdefault("OPENCV_VIDEOIO_PRIORITY_OBSENSOR", "0")
os.environ.setdefault("OPENCV_VIDEOIO_DEBUG", "0")
import threading
import time
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import cv2
import numpy as np
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

try:
    from PIL import Image, ImageTk  # type: ignore
    PIL_AVAILABLE = True
except Exception:
    PIL_AVAILABLE = False

try:
    import serial  # type: ignore
    SERIAL_AVAILABLE = True
except Exception:
    serial = None
    SERIAL_AVAILABLE = False


# ============================================================
# Config - sua nhanh tai day
# ============================================================
DEFAULT_CAMERA_INDEX = 1         # Webcam USB thuong la 0, neu laptop co camera san thi thu 1 hoac 2
DEFAULT_CAMERA_WIDTH = 640
DEFAULT_CAMERA_HEIGHT = 480
DEFAULT_CAMERA_FPS = 30
APP_TITLE = "Conveyor Inspection - USB Webcam Mode"
LOG_FILE = "inspection_log_usb_webcam.xlsx"

# Vung ROI va zone. Camera dat ngang voi bang tai nen zone la mot cot doc.
ROI_W = 420
ROI_H = 320
ZONE_W_RATIO = 0.32     # zone doc o giua ROI, tang/giam neu muon bat vat som/muon hon
MIN_ZONE_OVERLAP_RATIO = 0.12

# Phat hien 1 vat trong khoang 500-700 ms. Mac dinh lay 600 ms cho on dinh.
MIN_VALID_PRESENCE_SEC = 0.50
SCAN_WINDOW_SEC = 0.50
MAX_SCAN_WINDOW_SEC = 0.80
REARM_ABSENCE_SEC = 0.40  # vat ra khoi zone ngan hon 3s de phu hop bang tai chay lien tuc

# Nguong loc anh
# Anh webcam / camera re tien thuong nhieu va mau yeu, nen nguong HSV ben duoi duoc mo rong hon ESP32-CAM.
MIN_AREA = 1800
MASK_OPEN_ITERS = 1
MASK_CLOSE_ITERS = 2
ANTI_GLARE_SAT_MAX = 55
ANTI_GLARE_VAL_MIN = 220
USE_CLAHE_FOR_LOW_QUALITY_IMAGE = True

# Tinh thoi diem gap NG va dieu khien bang tai/robot.
# Python gui tung lenh dang text + "\n" qua Serial.
START_CONVEYOR_COMMAND = "B"     # Arduino: chay bang tai
STOP_CONVEYOR_COMMAND = "S"      # Arduino: dung bang tai
PICK_POINT_COMMANDS = {
    1: "1",                      # Arduino: robot gap diem 1
    2: "2",                      # Arduino: robot gap diem 2
    3: "3",                      # Arduino: robot gap diem 3
}

# ============================================================
# CHE DO MOI: PC PHAT HIEN TOA DO XYZ, ARDUINO TINH THOI DIEM GAP
# ============================================================
# Python se KHONG con chon diem 1/2/3 nua khi gap san pham loi.
# Khi camera ket luan KHONG DAT, PC lay tam vat trong anh, doi sang toa do robot
# va gui 1 dong serial dang: P,<object_no>,<x_cm>,<y_cm>,<z_cm>

# Arduino se tu tinh thoi diem bat dau robot dua vao vat dua tren hang so timing ben Arduino.
USE_COORDINATE_PICK_MODE = True
COORDINATE_PICK_COMMAND_PREFIX = "P"
COORD_SERIAL_DECIMALS = 2

# Can hieu chuan theo setup thuc te.
# He toa do o day dung don vi cm de khop voi code IK Arduino hien tai (L1=30, L2=25).
# Mac dinh: robot gap tren mot duong pick co X co dinh, Y thay doi theo vi tri vat trong anh.
# Neu camera/robot da can affine day du, chi can sua cac hang so ben duoi, khong can sua GUI.
ROBOT_PICK_X_CM = 35.0                  # X robot tai duong gap/pick line
ROBOT_PICK_Y_AT_ROI_CENTER_CM = 0.0      # Y robot khi tam vat nam giua ROI theo chieu ngang bang tai
ROBOT_PICK_Z_CM = 0.0                   # Z robot luc gap vat
ROBOT_CM_PER_PIXEL_LATERAL = 0.070      # cm/pixel theo truc ngang mat bang cat qua bang tai
ROBOT_CM_PER_PIXEL_ALONG_IMAGE = 0.000  # de 0 neu X la pick line co dinh; dat !=0 neu muon bu theo pixel doc/chay bang tai
COORD_AVERAGE_LAST_N = 12               # lay trung binh N frame cuoi de giam nhieu toa do

# Ghi chu cho log/GUI: phai khop voi OBJECT_TRAVEL_CAMERA_TO_PICK_MS ben Arduino.
ARDUINO_OBJECT_TRAVEL_CAMERA_TO_PICK_MS = 2200
ARDUINO_ROBOT_REACH_TO_COORD_MS = 2200

# ============================================================
# LOGIC GAP MOI - 3 DIEM, TOAN BO MOC CHINH = 2200 ms
# ============================================================
# Cac moc thoi gian duoc tinh TU LUC CAMERA DA KET LUAN VAT KHONG DAT.
# - Vat tu camera/T_check den Point 1: 2200 ms.
# - Vat di giua 2 point lien tiep: 2200 ms.
# - Robot tu luc nhan lenh den moi point gap: 2200 ms.
# Vi vay muon gap Point N thi gui lenh khi vat vua den Point N-1.
# Point 1: gui ngay khi camera ket luan FAIL.
# Point 2: gui sau 2200 ms tinh tu T_check.
# Point 3: gui sau 4400 ms tinh tu T_check.
TIME_AFTER_DECISION_TO_POINT1_MS = 2200
TIME_BETWEEN_PICK_POINTS_MS = 2200
ROBOT_REACH_PICK_POINT_MS = 2200

# A la thoi gian giua 2 lan camera ket luan FAIL lien tiep.
# Logic moi:
# - Mac dinh moi vat FAIL gap tai Point 1.
# - Neu A < 2200 ms thi vat sau qua gan vat truoc, phai day sang point phia sau.
# - Point 3 la diem cuoi. Neu vat truoc da o Point 3 va vat sau van A < 2200 ms,
#   vat sau khong con diem de day tiep, nen dung bang tai khi vat sau den Point 3 va gap tai do.
# - Neu A >= 2200 ms thi du khoang cach, quay ve mac dinh Point 1.
A_PUSH_NEXT_POINT_MS = TIME_BETWEEN_PICK_POINTS_MS
A_ALLOW_SAME_POINT_MS = TIME_BETWEEN_PICK_POINTS_MS
A_TOO_CLOSE_MS = A_PUSH_NEXT_POINT_MS

# Giu cac ten nguong cu de khong lam hong doan code/ghi chu nao co the tham chieu,
# nhung logic 3 diem moi chi can nguong A_PUSH_NEXT_POINT_MS.
A_BACK_1_POINT_MS = 2 * TIME_BETWEEN_PICK_POINTS_MS
A_BACK_2_POINTS_MS = 3 * TIME_BETWEEN_PICK_POINTS_MS
A_BACK_3_POINTS_MS = 4 * TIME_BETWEEN_PICK_POINTS_MS
A_OPEN_EXTRA_1_POINT_MS = A_BACK_1_POINT_MS
A_OPEN_EXTRA_2_POINTS_MS = A_BACK_2_POINTS_MS
A_OPEN_EXTRA_3_POINTS_MS = A_BACK_3_POINTS_MS

DEFAULT_PICK_POINT = 1
LAST_PICK_POINT = 3
NORMAL_PICK_POINTS = [1, 2, 3]
# Chi con 3 diem gap. Khi qua tai o Point 3, gui lenh dung bang tai roi gui lenh 3 ngay.
FINAL_POINT_CONSECUTIVE_BUSY_MS = 0
ROBOT_TO_PICK_POINT_MS = {
    1: ROBOT_REACH_PICK_POINT_MS,
    2: ROBOT_REACH_PICK_POINT_MS,
    3: ROBOT_REACH_PICK_POINT_MS,
}
ROBOT_PICK_CYCLE_MS = 2200       # thoi gian bang tai dung de robot gap xong 1 vat tai Point 3
ROBOT_STATUS_DISPLAY_MS = 900    # chi hien "Robot dang gap" ngan gon tren GUI, khong khoa camera
FINAL_POINT_STOP_SAFETY_MS = 0

# Lap lich khi nhieu vat FAIL lien tiep:
# - Robot khong nhan 2 lenh gap qua sat nhau. Moi lenh chiem robot toi thieu 2200 ms.
# - Neu Point 1/2/3 deu khong con slot hop le, vat duoc dua vao hang doi dung tai Point 3.
# - Khi da co hang doi dung Point 3, cac vat FAIL moi cung vao hang doi Point 3 de tranh lenh gap
#   dang chay bi sai thoi diem do bang tai tam dung.
ROBOT_MIN_COMMAND_INTERVAL_MS = ROBOT_PICK_CYCLE_MS

# Serial robot. De trong neu chua can gui that.

DEFAULT_SERIAL_PORT = "COM9"         # vi du Windows: COM3, COM4; Linux: /dev/ttyUSB0
DEFAULT_SERIAL_BAUD = 115200

# Hien thi trong GUI
LIVE_VIEW_SIZE = (900, 430)
MASK_VIEW_SIZE = (900, 260)
UPDATE_INTERVAL_MS = 30


# ============================================================
# Data classes
# ============================================================
@dataclass
class ShapeFeatures:
    area: float
    perimeter: float
    aspect_ratio: float
    extent: float
    solidity: float
    circularity: float
    fill_ratio: float
    hole_ratio: float
    core_fill_ratio: float
    core_hole_ratio: float


@dataclass
class Candidate:
    color_name: str
    contour: np.ndarray
    mask: np.ndarray
    features: ShapeFeatures
    bbox: Tuple[int, int, int, int]  # local bbox in ROI


@dataclass
class ObjectCoordinate:
    x_cm: float
    y_cm: float
    z_cm: float
    image_cx_px: float
    image_cy_px: float
    roi_cx_px: float
    roi_cy_px: float


@dataclass
class InspectionRecord:
    object_no: int
    timestamp: str
    color: str
    result: str
    votes_total: int
    votes_ok: int
    presence_ms: int
    decision_ms: int
    trigger_command: str
    command_delay_ms: int
    timing_note: str
    shape_score_avg: float
    area_ratio_avg: float
    aspect_diff_avg: float
    extent_diff_avg: float
    solidity_diff_avg: float
    circularity_diff_avg: float
    fill_ratio_diff_avg: float
    hole_ratio_delta_avg: float
    core_fill_diff_avg: float
    core_hole_delta_avg: float


# ============================================================
# Excel Logger
# ============================================================
class ExcelLogger:
    def __init__(self, path: str) -> None:
        self.path = path
        self._ensure_file()

    def _ensure_file(self) -> None:
        if os.path.exists(self.path):
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "inspection_log"
        headers = [
            "timestamp",
            "object_no",
            "color",
            "result",
            "votes_total",
            "votes_ok",
            "presence_ms",
            "decision_ms",
            "trigger_command",
            "command_delay_ms",
            "timing_note",
            "shape_score_avg",
            "area_ratio_avg",
            "aspect_diff_avg",
            "extent_diff_avg",
            "solidity_diff_avg",
            "circularity_diff_avg",
            "fill_ratio_diff_avg",
            "hole_ratio_delta_avg",
            "core_fill_diff_avg",
            "core_hole_delta_avg",
        ]
        ws.append(headers)

        header_fill = PatternFill("solid", fgColor="1F4E78")
        for cell in ws[1]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        widths = [20, 10, 12, 14, 12, 10, 12, 12, 16, 16, 34, 16, 16, 16, 16, 18, 18, 18, 18, 18, 18]
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width

        ws.freeze_panes = "A2"
        wb.save(self.path)

    def append(self, r: InspectionRecord) -> None:
        wb = load_workbook(self.path)
        ws = wb.active
        ws.append([
            r.timestamp,
            r.object_no,
            r.color,
            r.result,
            r.votes_total,
            r.votes_ok,
            r.presence_ms,
            r.decision_ms,
            r.trigger_command,
            r.command_delay_ms,
            r.timing_note,
            round(r.shape_score_avg, 6),
            round(r.area_ratio_avg, 6),
            round(r.aspect_diff_avg, 6),
            round(r.extent_diff_avg, 6),
            round(r.solidity_diff_avg, 6),
            round(r.circularity_diff_avg, 6),
            round(r.fill_ratio_diff_avg, 6),
            round(r.hole_ratio_delta_avg, 6),
            round(r.core_fill_diff_avg, 6),
            round(r.core_hole_delta_avg, 6),
        ])

        row = ws.max_row
        result_cell = ws.cell(row=row, column=4)
        if r.result == "DAT":
            result_cell.fill = PatternFill("solid", fgColor="C6EFCE")
            result_cell.font = Font(color="006100", bold=True)
        else:
            result_cell.fill = PatternFill("solid", fgColor="FFC7CE")
            result_cell.font = Font(color="9C0006", bold=True)

        wb.save(self.path)


# ============================================================
# USB webcam reader thread
# ============================================================
def parse_camera_source(value: str):
    """Tra ve int neu nguoi dung nhap 0/1/2, nguoc lai tra ve chuoi path/video URL."""
    text = value.strip()
    if text == "":
        return DEFAULT_CAMERA_INDEX
    try:
        return int(text)
    except ValueError:
        return text


class WebcamReader:
    def __init__(self, camera_source=DEFAULT_CAMERA_INDEX, width: int = DEFAULT_CAMERA_WIDTH, height: int = DEFAULT_CAMERA_HEIGHT, fps: int = DEFAULT_CAMERA_FPS) -> None:
        self.camera_source = camera_source
        self.width = int(width)
        self.height = int(height)
        self.fps = int(fps)
        self.cap = None
        self.latest_frame: Optional[np.ndarray] = None
        self.lock = threading.Lock()
        self.running = False
        self.thread: Optional[threading.Thread] = None
        self.last_ok_time = 0.0
        self.last_error = ""

    def start(self) -> None:
        if self.running:
            return
        self.running = True
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    def _configure_capture(self, cap) -> None:
        try:
            # Dat MJPG truoc khi dat do phan giai de nhieu webcam USB nhan dung mode.
            cap.set(cv2.CAP_PROP_FOURCC, cv2.VideoWriter_fourcc(*"MJPG"))
            cap.set(cv2.CAP_PROP_FRAME_WIDTH, self.width)
            cap.set(cv2.CAP_PROP_FRAME_HEIGHT, self.height)
            cap.set(cv2.CAP_PROP_FPS, self.fps)
            cap.set(cv2.CAP_PROP_BUFFERSIZE, 1)
        except Exception:
            pass

    def _backend_name(self, backend) -> str:
        names = {
            getattr(cv2, "CAP_MSMF", -1): "MSMF",
            getattr(cv2, "CAP_DSHOW", -2): "DSHOW",
            getattr(cv2, "CAP_ANY", 0): "ANY",
        }
        return names.get(backend, str(backend))

    def _candidate_sources(self):
        # Neu nguoi dung nhap index sai, tu dong thu them 0..5.
        if isinstance(self.camera_source, int):
            result = [self.camera_source]
            for i in range(6):
                if i not in result:
                    result.append(i)
            return result
        return [self.camera_source]

    def _candidate_backends(self):
        # Windows: uu tien MSMF truoc. DSHOW co the loi voi NVIDIA Broadcast/virtual camera.
        if os.name == "nt":
            backends = []
            if hasattr(cv2, "CAP_MSMF"):
                backends.append(cv2.CAP_MSMF)
            if hasattr(cv2, "CAP_DSHOW"):
                backends.append(cv2.CAP_DSHOW)
            backends.append(cv2.CAP_ANY)
            return backends
        return [cv2.CAP_ANY]

    def _try_open(self, source, backend):
        cap = None
        try:
            cap = cv2.VideoCapture(source, backend)
            if not cap.isOpened():
                if cap is not None:
                    cap.release()
                return None

            self._configure_capture(cap)

            # Doc vai frame dau, vi webcam USB thuong can 100-300 ms de on dinh.
            for _ in range(12):
                ok, frame = cap.read()
                if ok and frame is not None and frame.size > 0:
                    self.camera_source = source
                    self.last_error = ""
                    return cap
                time.sleep(0.03)

            cap.release()
            return None
        except Exception as exc:
            self.last_error = f"Loi mo webcam {source} bang {self._backend_name(backend)}: {exc}"
            try:
                if cap is not None:
                    cap.release()
            except Exception:
                pass
            return None

    def _open_capture(self):
        for source in self._candidate_sources():
            for backend in self._candidate_backends():
                cap = self._try_open(source, backend)
                if cap is not None:
                    self.last_error = f"Da mo webcam index {source} bang backend {self._backend_name(backend)}"
                    return cap

        self.last_error = (
            f"Khong mo duoc webcam. Hay dong Camera/Zoom/OBS/NVIDIA Broadcast, "
            f"sau do thu Camera index 0, 1, 2 va do phan giai 640x480."
        )
        return None

    def _run(self) -> None:
        while self.running:
            if self.cap is None or not self.cap.isOpened():
                self.cap = self._open_capture()
                if self.cap is None:
                    time.sleep(0.8)
                    continue

            ok, frame = self.cap.read()
            if not ok or frame is None:
                try:
                    self.cap.release()
                except Exception:
                    pass
                self.cap = None
                time.sleep(0.2)
                continue

            self.last_ok_time = time.time()
            with self.lock:
                self.latest_frame = frame

        try:
            if self.cap is not None:
                self.cap.release()
        except Exception:
            pass

    def get_latest_frame(self) -> Optional[np.ndarray]:
        with self.lock:
            if self.latest_frame is None:
                return None
            return self.latest_frame.copy()

    def stop(self) -> None:
        self.running = False
        try:
            if self.cap is not None:
                self.cap.release()
        except Exception:
            pass


# ============================================================
# Serial sender - optional
# ============================================================
class RobotCommandSender:
    def __init__(self) -> None:
        self.ser = None
        self.port = ""
        self.baud = DEFAULT_SERIAL_BAUD

    def connect(self, port: str, baud: int) -> Tuple[bool, str]:
        self.close()
        self.port = port.strip()
        self.baud = int(baud)

        if not self.port:
            return False, "Chua khai bao cong COM, dang o che do mo phong."
        if not SERIAL_AVAILABLE:
            return False, "Chua cai pyserial. Cai bang: pip install pyserial"

        try:
            self.ser = serial.Serial(self.port, self.baud, timeout=1)  # type: ignore[union-attr]
            time.sleep(2.0)
            return True, f"Da ket noi robot qua {self.port} @ {self.baud}."
        except Exception as exc:
            self.ser = None
            return False, f"Khong ket noi duoc {self.port}: {exc}"

    def send(self, command: str) -> Tuple[bool, str]:
        command_text = command.strip()
        if not command_text:
            return False, "Lenh rong."
        if self.ser is None:
            return False, f"MO PHONG: se gui lenh {command_text} neu da ket noi COM."
        try:
            self.ser.write((command_text + "\n").encode("utf-8"))
            return True, f"Da gui robot: {command_text}"
        except Exception as exc:
            return False, f"Loi gui serial: {exc}"

    def close(self) -> None:
        try:
            if self.ser is not None:
                self.ser.close()
        except Exception:
            pass
        self.ser = None


# ============================================================
# Vision helpers
# ============================================================
def default_color_ranges() -> Dict[str, List[Tuple[Tuple[int, int, int], Tuple[int, int, int]]]]:
    # HSV range da mo rong de bat mau tot hon khi anh webcam bi toi, nhieu hoac saturation yeu.
    # Neu bi nhieu nen, tang S_min len 60-80; neu bi mat vat, giam S_min/V_min xuong 35-45.
    return {
        "BLUE": [
            ((85, 45, 25), (145, 255, 255)),
        ],
        "YELLOW": [
            ((12, 45, 35), (48, 255, 255)),
        ],
        "RED": [
            ((0, 45, 30), (18, 255, 255)),
            ((160, 45, 30), (179, 255, 255)),
        ],
    }


def centered_roi(frame: np.ndarray, roi_w: int, roi_h: int) -> Tuple[int, int, int, int]:
    h, w = frame.shape[:2]
    x = max(0, (w - roi_w) // 2)
    y = max(0, (h - roi_h) // 2)
    return x, y, min(roi_w, w), min(roi_h, h)


def intersect_area(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> int:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    x1 = max(ax, bx)
    y1 = max(ay, by)
    x2 = min(ax + aw, bx + bw)
    y2 = min(ay + ah, by + bh)
    return max(0, x2 - x1) * max(0, y2 - y1)


def make_mask_for_color(hsv: np.ndarray, color_ranges: List[Tuple[Tuple[int, int, int], Tuple[int, int, int]]]) -> np.ndarray:
    # Nguong mau chinh
    mask = None
    for low, high in color_ranges:
        part = cv2.inRange(hsv, low, high)
        mask = part if mask is None else cv2.bitwise_or(mask, part)

    # Loai bo vung loe trang: V cao nhung S thap.
    h_ch, s_ch, v_ch = cv2.split(hsv)
    glare = ((s_ch <= ANTI_GLARE_SAT_MAX) & (v_ch >= ANTI_GLARE_VAL_MIN)).astype(np.uint8) * 255
    mask = cv2.bitwise_and(mask, cv2.bitwise_not(glare))

    kernel = np.ones((3, 3), np.uint8)
    mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, kernel, iterations=MASK_OPEN_ITERS)
    mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel, iterations=MASK_CLOSE_ITERS)
    return mask


def largest_contour(mask: np.ndarray, min_area: float) -> Optional[np.ndarray]:
    contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not contours:
        return None
    good = [c for c in contours if cv2.contourArea(c) >= min_area]
    if not good:
        return None
    return max(good, key=cv2.contourArea)


def extract_features(cnt: np.ndarray, mask: np.ndarray) -> ShapeFeatures:
    area = float(cv2.contourArea(cnt))
    perimeter = float(cv2.arcLength(cnt, True))
    x, y, w, h = cv2.boundingRect(cnt)
    aspect_ratio = (w / h) if h > 0 else 0.0
    bbox_area = float(w * h) if w > 0 and h > 0 else 1.0
    extent = area / bbox_area

    hull = cv2.convexHull(cnt)
    hull_area = float(cv2.contourArea(hull))
    solidity = (area / hull_area) if hull_area > 1e-6 else 0.0
    circularity = (4.0 * np.pi * area / (perimeter * perimeter)) if perimeter > 1e-6 else 0.0

    contour_mask = np.zeros(mask.shape, dtype=np.uint8)
    cv2.drawContours(contour_mask, [cnt], -1, 255, thickness=-1)
    filled_area = float(cv2.countNonZero(contour_mask))
    white_inside = float(cv2.countNonZero(cv2.bitwise_and(mask, contour_mask)))

    fill_ratio = (white_inside / filled_area) if filled_area > 1e-6 else 0.0
    hole_ratio = max(0.0, 1.0 - fill_ratio)

    erode_size = max(3, int(min(w, h) * 0.08))
    if erode_size % 2 == 0:
        erode_size += 1
    kernel = np.ones((erode_size, erode_size), np.uint8)
    core_mask = cv2.erode(contour_mask, kernel, iterations=1)

    core_area = float(cv2.countNonZero(core_mask))
    if core_area < 50:
        core_mask = contour_mask.copy()
        core_area = float(cv2.countNonZero(core_mask))

    white_inside_core = float(cv2.countNonZero(cv2.bitwise_and(mask, core_mask)))
    core_fill_ratio = (white_inside_core / core_area) if core_area > 1e-6 else fill_ratio

    holes_mask = cv2.bitwise_and(core_mask, cv2.bitwise_not(mask))
    num_labels, labels, stats, _ = cv2.connectedComponentsWithStats(holes_mask, connectivity=8)
    min_hole_area = max(20, int(area * 0.008))
    significant_hole_area = 0
    for label in range(1, num_labels):
        comp_area = int(stats[label, cv2.CC_STAT_AREA])
        if comp_area >= min_hole_area:
            significant_hole_area += comp_area

    core_hole_ratio = (significant_hole_area / core_area) if core_area > 1e-6 else 0.0

    return ShapeFeatures(
        area=area,
        perimeter=perimeter,
        aspect_ratio=aspect_ratio,
        extent=extent,
        solidity=solidity,
        circularity=circularity,
        fill_ratio=fill_ratio,
        hole_ratio=hole_ratio,
        core_fill_ratio=core_fill_ratio,
        core_hole_ratio=core_hole_ratio,
    )


def detect_best_candidate(
    roi_bgr: np.ndarray,
    allowed_color: Optional[str] = None,
) -> Tuple[Optional[Candidate], Dict[str, np.ndarray]]:
    # Blur nhe de giam nhieu webcam, khong lam mat bien qua nhieu.
    roi_blur = cv2.GaussianBlur(roi_bgr, (3, 3), 0)
    hsv = cv2.cvtColor(roi_blur, cv2.COLOR_BGR2HSV)

    # Tang tuong phan kenh V de bat mau tot hon khi webcam bi toi/chat luong kem.
    if USE_CLAHE_FOR_LOW_QUALITY_IMAGE:
        h_ch, s_ch, v_ch = cv2.split(hsv)
        clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
        v_ch = clahe.apply(v_ch)
        hsv = cv2.merge([h_ch, s_ch, v_ch])
    color_defs = default_color_ranges()
    best: Optional[Candidate] = None
    all_masks: Dict[str, np.ndarray] = {}

    colors_to_check = [allowed_color] if allowed_color in color_defs else list(color_defs.keys())

    for color_name in colors_to_check:
        mask = make_mask_for_color(hsv, color_defs[color_name])
        all_masks[color_name] = mask

        cnt = largest_contour(mask, MIN_AREA)
        if cnt is None:
            continue

        feat = extract_features(cnt, mask)
        x, y, w, h = cv2.boundingRect(cnt)

        cand = Candidate(
            color_name=color_name,
            contour=cnt,
            mask=mask,
            features=feat,
            bbox=(x, y, w, h),
        )

        if best is None or cand.features.area > best.features.area:
            best = cand

    return best, all_masks


def compare_to_reference(
    current: Candidate,
    ref_contour: np.ndarray,
    ref_feat: ShapeFeatures,
) -> Tuple[bool, Dict[str, float]]:
    shape_score = float(cv2.matchShapes(current.contour, ref_contour, cv2.CONTOURS_MATCH_I1, 0.0))
    area_ratio = current.features.area / ref_feat.area if ref_feat.area > 1e-6 else 0.0
    aspect_diff = abs(current.features.aspect_ratio - ref_feat.aspect_ratio)
    extent_diff = abs(current.features.extent - ref_feat.extent)
    solidity_diff = abs(current.features.solidity - ref_feat.solidity)
    circularity_diff = abs(current.features.circularity - ref_feat.circularity)
    fill_ratio_diff = abs(current.features.fill_ratio - ref_feat.fill_ratio)
    hole_ratio_delta = max(0.0, current.features.hole_ratio - ref_feat.hole_ratio)
    core_fill_diff = abs(current.features.core_fill_ratio - ref_feat.core_fill_ratio)
    core_hole_delta = max(0.0, current.features.core_hole_ratio - ref_feat.core_hole_ratio)

    # Dieu kien duoc noi long vua phai cho vat dang chay, nhung them extent/circularity de danh gia on hon.
    checks = {
        "area": 0.95 <= area_ratio <= 1.10,
        "aspect": aspect_diff <= 0.05,
        "extent": extent_diff <= 0.05,
        "solidity": solidity_diff <= 0.060,
        "circularity": circularity_diff <= 0.06,
        "shape": shape_score <= 0.040,
        "fill": fill_ratio_diff <= 0.03,
        "hole": hole_ratio_delta <= 0.03,
        "core_fill": core_fill_diff <= 0.06,
        "core_hole": core_hole_delta <= 0.03,
    }

    outer_pass_count = sum(int(checks[k]) for k in ("area", "aspect", "extent", "solidity", "circularity", "shape"))
    inner_pass_count = sum(int(checks[k]) for k in ("fill", "hole", "core_fill", "core_hole"))
    passed = outer_pass_count >= 5 and inner_pass_count >= 3

    return passed, {
        "shape_score": shape_score,
        "area_ratio": area_ratio,
        "aspect_diff": aspect_diff,
        "extent_diff": extent_diff,
        "solidity_diff": solidity_diff,
        "circularity_diff": circularity_diff,
        "fill_ratio_diff": fill_ratio_diff,
        "hole_ratio_delta": hole_ratio_delta,
        "core_fill_diff": core_fill_diff,
        "core_hole_delta": core_hole_delta,
    }


def fit_image_to_box(image_bgr: np.ndarray, target_w: int, target_h: int) -> np.ndarray:
    if target_w <= 10 or target_h <= 10:
        target_w, target_h = 640, 360
    h, w = image_bgr.shape[:2]
    if h <= 0 or w <= 0:
        return np.zeros((target_h, target_w, 3), dtype=np.uint8)
    scale = min(target_w / w, target_h / h)
    new_w = max(1, int(w * scale))
    new_h = max(1, int(h * scale))
    resized = cv2.resize(image_bgr, (new_w, new_h), interpolation=cv2.INTER_AREA)
    canvas = np.zeros((target_h, target_w, 3), dtype=np.uint8)
    x = (target_w - new_w) // 2
    y = (target_h - new_h) // 2
    canvas[y:y + new_h, x:x + new_w] = resized
    return canvas


def cv_bgr_to_tk_photo(image_bgr: np.ndarray):
    rgb = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2RGB)
    if PIL_AVAILABLE:
        return ImageTk.PhotoImage(Image.fromarray(rgb))

    ok, buf = cv2.imencode(".ppm", rgb)
    if not ok:
        return None
    return tk.PhotoImage(data=buf.tobytes(), format="PPM")


def mask_to_bgr(mask: np.ndarray) -> np.ndarray:
    if mask.ndim == 2:
        return cv2.cvtColor(mask, cv2.COLOR_GRAY2BGR)
    return mask


# ============================================================
# Main App
# ============================================================
class InspectionApp:
    def __init__(self, root: tk.Tk, camera_source=DEFAULT_CAMERA_INDEX, camera_width: int = DEFAULT_CAMERA_WIDTH, camera_height: int = DEFAULT_CAMERA_HEIGHT, camera_fps: int = DEFAULT_CAMERA_FPS) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1360x820")
        self.root.minsize(1100, 650)
        self.root.configure(bg="#0f172a")

        self.camera_source = camera_source
        self.camera_width = int(camera_width)
        self.camera_height = int(camera_height)
        self.camera_fps = int(camera_fps)
        self.stream = WebcamReader(camera_source, self.camera_width, self.camera_height, self.camera_fps)
        self.logger = ExcelLogger(LOG_FILE)
        self.robot = RobotCommandSender()

        self.program_running = False
        self.is_closing = False

        self.reference_contour: Optional[np.ndarray] = None
        self.reference_features: Optional[ShapeFeatures] = None
        self.reference_color: Optional[str] = None

        self.active_session = False
        self.waiting_clear = False
        self.session_start_time = 0.0
        self.session_votes: List[bool] = []
        self.session_metrics: List[Dict[str, float]] = []
        self.session_coords: List[ObjectCoordinate] = []
        self.session_color = "-"
        self.session_result_text = "-"
        self.last_absence_start = time.monotonic()
        self.current_present = False
        self.ignore_until_clear = False
        self.last_candidate: Optional[Candidate] = None
        self.last_object_coordinate: Optional[ObjectCoordinate] = None
        self.last_frame: Optional[np.ndarray] = None
        self.last_mask: Optional[np.ndarray] = None
        self.last_trigger_time = 0.0
        self.pending_robot_after_ids: List[str] = []
        # Camera/vision khong bao gio doi robot san sang. Moi vat loi duoc check va hen lenh doc lap.
        self.robot_busy_until_ms = 0
        self.robot_busy = False  # chi phuc vu hien thi/noi bo, khong dung de khoa luong kiem tra
        self.robot_status_seq = 0
        self.last_fail_t_check_real_ms: Optional[int] = None  # moc T_check thuc cua vat FAIL truoc
        self.last_fail_t_check_conveyor_ms: Optional[int] = None  # moc T_check theo dong ho bang tai cua vat FAIL truoc
        self.last_fail_point: Optional[int] = None

        # Dong ho bang tai: thoi gian nay bi dong bang khi he thong dung bang tai tai Point 3.
        # Dung de tinh dung thoi diem vat sau vua cham Point 3, ke ca khi co nhieu vat Point 3 lien tiep.
        self.conveyor_paused_by_system = False
        self.system_pause_started_ms: Optional[int] = None
        self.total_system_pause_ms = 0
        self.final_point_stop_queue: List[Dict[str, object]] = []
        self.final_point_stop_queue_active = False
        self.final_point_stop_queue_seq = 0

        # Bang lap lich moi cho vat FAIL lien tiep.
        # Tat ca moc duoi day dung dong ho bang tai, khong dung real-time thuan, de khi bang tai dung
        # thi cac vat phia sau khong bi tinh den diem gap qua som.
        self.fail_pick_jobs: List[Dict[str, object]] = []
        self.fail_pick_job_seq = 0
        self.robot_available_conveyor_ms = 0

        self.total_count = 0
        self.ok_count = 0
        self.ng_count = 0

        self.status_var = tk.StringVar(value="DANG MO WEBCAM USB...")
        self.qty_var = tk.StringVar(value="0")
        self.ok_var = tk.StringVar(value="0")
        self.ng_var = tk.StringVar(value="0")
        self.color_var = tk.StringVar(value="-")
        self.result_var = tk.StringVar(value="-")
        self.sample_var = tk.StringVar(value="CHUA LAY MAU")
        self.mode_var = tk.StringVar(value="DUNG")
        self.camera_index_var = tk.StringVar(value=str(self.camera_source))
        self.camera_width_var = tk.StringVar(value=str(self.camera_width))
        self.camera_height_var = tk.StringVar(value=str(self.camera_height))
        self.camera_fps_var = tk.StringVar(value=str(self.camera_fps))
        self.serial_port_var = tk.StringVar(value=DEFAULT_SERIAL_PORT)
        self.serial_status_var = tk.StringVar(value="Robot: chua ket noi / che do mo phong")
        self.timing_var = tk.StringVar(value=self._timing_text())

        self._photo_live = None
        self._photo_mask = None

        self._build_ui()
        self.stream.start()
        self.root.after(80, self.update_loop)
        self.root.protocol("WM_DELETE_WINDOW", self.on_exit)

    def _timing_text(self) -> str:
        # Trang thai hien thi gon cho GUI. Khong hien cong thuc timing/diem gap thu cong.
        return "He thong: dang cho san pham | che do gap theo toa do XYZ"

    def _build_ui(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("Root.TFrame", background="#0f172a")
        style.configure("Panel.TFrame", background="#111827")
        style.configure("Card.TFrame", background="#1f2937")
        style.configure("Title.TLabel", background="#0f172a", foreground="#e5e7eb", font=("Segoe UI", 17, "bold"))
        style.configure("Sub.TLabel", background="#0f172a", foreground="#94a3b8", font=("Segoe UI", 10))
        style.configure("CardTitle.TLabel", background="#1f2937", foreground="#9ca3af", font=("Segoe UI", 10, "bold"))
        style.configure("CardValue.TLabel", background="#1f2937", foreground="#ffffff", font=("Segoe UI", 18, "bold"))
        style.configure("Info.TLabel", background="#111827", foreground="#d1d5db", font=("Segoe UI", 10))
        style.configure("Status.TLabel", background="#111827", foreground="#38bdf8", font=("Segoe UI", 12, "bold"))
        style.configure("Display.TLabel", background="#000000", foreground="#ffffff")
        style.configure("Action.TButton", font=("Segoe UI", 10, "bold"), padding=6)
        style.configure("TLabelframe", background="#111827", foreground="#e5e7eb")
        style.configure("TLabelframe.Label", background="#111827", foreground="#e5e7eb", font=("Segoe UI", 10, "bold"))

        root_frame = ttk.Frame(self.root, style="Root.TFrame", padding=12)
        root_frame.pack(fill="both", expand=True)
        root_frame.grid_columnconfigure(0, weight=0)
        root_frame.grid_columnconfigure(1, weight=1)
        root_frame.grid_rowconfigure(1, weight=1)

        header = ttk.Frame(root_frame, style="Root.TFrame")
        header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
        ttk.Label(header, text="HE THONG KIEM TRA CHAT LUONG SAN PHAM", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="USB Webcam + OpenCV + Robot Arm | Phan loai va xu ly san pham loi", style="Sub.TLabel").pack(anchor="w")

        # Left panel is scrollable so ROBOT controls are never hidden on small screens.
        left_outer = ttk.Frame(root_frame, style="Panel.TFrame", width=385)
        left_outer.grid(row=1, column=0, sticky="nsw", padx=(0, 12))
        left_outer.grid_propagate(False)
        left_outer.grid_rowconfigure(0, weight=1)
        left_outer.grid_columnconfigure(0, weight=1)

        left_canvas = tk.Canvas(left_outer, bg="#111827", highlightthickness=0, width=365)
        left_scrollbar = ttk.Scrollbar(left_outer, orient="vertical", command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=left_scrollbar.set)
        left_canvas.grid(row=0, column=0, sticky="nsew")
        left_scrollbar.grid(row=0, column=1, sticky="ns")

        left = ttk.Frame(left_canvas, style="Panel.TFrame", padding=10)
        left_window = left_canvas.create_window((0, 0), window=left, anchor="nw")

        def _update_left_scroll_region(event=None) -> None:
            left_canvas.configure(scrollregion=left_canvas.bbox("all"))

        def _resize_left_content(event) -> None:
            left_canvas.itemconfigure(left_window, width=event.width)

        def _on_left_mousewheel(event) -> None:
            if event.delta:
                left_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        left.bind("<Configure>", _update_left_scroll_region)
        left_canvas.bind("<Configure>", _resize_left_content)
        left_canvas.bind("<MouseWheel>", _on_left_mousewheel)
        left.bind("<MouseWheel>", _on_left_mousewheel)

        right = ttk.Frame(root_frame, style="Panel.TFrame", padding=10)
        right.grid(row=1, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(0, weight=3)
        right.grid_rowconfigure(1, weight=2)

        # Left: stat cards
        stats = ttk.Frame(left, style="Panel.TFrame")
        stats.pack(fill="x", pady=(0, 8))
        self._stat_card(stats, "TONG", self.qty_var, 0, 0)
        self._stat_card(stats, "DAT", self.ok_var, 0, 1)
        self._stat_card(stats, "NG", self.ng_var, 1, 0)
        self._stat_card(stats, "KET QUA", self.result_var, 1, 1)
        stats.grid_columnconfigure(0, weight=1)
        stats.grid_columnconfigure(1, weight=1)

        status_box = ttk.LabelFrame(left, text="TRANG THAI", padding=8)
        status_box.pack(fill="x", pady=(0, 8))
        ttk.Label(status_box, textvariable=self.mode_var, style="Status.TLabel").pack(anchor="w")
        ttk.Label(status_box, textvariable=self.status_var, style="Info.TLabel", wraplength=325).pack(anchor="w", pady=(4, 0))
        ttk.Label(status_box, textvariable=self.sample_var, style="Info.TLabel", wraplength=325).pack(anchor="w", pady=(6, 0))
        ttk.Label(status_box, textvariable=self.timing_var, style="Info.TLabel", wraplength=325).pack(anchor="w", pady=(6, 0))

        control_box = ttk.LabelFrame(left, text="DIEU KHIEN CHINH", padding=8)
        control_box.pack(fill="x", pady=(0, 8))
        btn_grid = ttk.Frame(control_box, style="Panel.TFrame")
        btn_grid.pack(fill="x")
        ttk.Button(btn_grid, text="LAY MAU", style="Action.TButton", command=self.capture_reference).grid(row=0, column=0, sticky="ew", padx=3, pady=3)
        ttk.Button(btn_grid, text="BAT DAU", style="Action.TButton", command=self.start_program).grid(row=0, column=1, sticky="ew", padx=3, pady=3)
        ttk.Button(btn_grid, text="DUNG", style="Action.TButton", command=self.stop_program).grid(row=1, column=0, sticky="ew", padx=3, pady=3)
        ttk.Button(btn_grid, text="RESET DEM", style="Action.TButton", command=self.reset_counter).grid(row=1, column=1, sticky="ew", padx=3, pady=3)
        ttk.Button(btn_grid, text="THOAT", style="Action.TButton", command=self.on_exit).grid(row=2, column=0, columnspan=2, sticky="ew", padx=3, pady=3)
        btn_grid.grid_columnconfigure(0, weight=1)
        btn_grid.grid_columnconfigure(1, weight=1)

        robot_box = ttk.LabelFrame(left, text="ROBOT / ARDUINO", padding=8)
        robot_box.pack(fill="x", pady=(0, 8))
        ttk.Label(robot_box, text="Cong ket noi robot:", style="Info.TLabel").pack(anchor="w")
        robot_row = ttk.Frame(robot_box, style="Panel.TFrame")
        robot_row.pack(fill="x", pady=(3, 6))
        ttk.Entry(robot_row, textvariable=self.serial_port_var, width=12).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(robot_row, text="KET NOI ROBOT", style="Action.TButton", command=self.connect_robot).pack(side="right")
        ttk.Label(robot_box, textvariable=self.serial_status_var, style="Status.TLabel", wraplength=325).pack(anchor="w")

        camera_box = ttk.LabelFrame(left, text="WEBCAM USB", padding=8)
        camera_box.pack(fill="x", pady=(0, 8))
        ttk.Label(camera_box, text="Camera index USB:", style="Info.TLabel").pack(anchor="w")
        ttk.Entry(camera_box, textvariable=self.camera_index_var).pack(fill="x", pady=(3, 6))

        cam_size_frame = ttk.Frame(camera_box, style="Panel.TFrame")
        cam_size_frame.pack(fill="x", pady=(0, 8))
        ttk.Label(cam_size_frame, text="W", style="Info.TLabel").grid(row=0, column=0, padx=(0, 3))
        ttk.Entry(cam_size_frame, textvariable=self.camera_width_var, width=7).grid(row=0, column=1, sticky="ew", padx=(0, 6))
        ttk.Label(cam_size_frame, text="H", style="Info.TLabel").grid(row=0, column=2, padx=(0, 3))
        ttk.Entry(cam_size_frame, textvariable=self.camera_height_var, width=7).grid(row=0, column=3, sticky="ew", padx=(0, 6))
        ttk.Label(cam_size_frame, text="FPS", style="Info.TLabel").grid(row=0, column=4, padx=(0, 3))
        ttk.Entry(cam_size_frame, textvariable=self.camera_fps_var, width=5).grid(row=0, column=5, sticky="ew")
        cam_size_frame.grid_columnconfigure(1, weight=1)
        cam_size_frame.grid_columnconfigure(3, weight=1)

        ttk.Button(camera_box, text="KET NOI LAI WEBCAM", command=self.restart_camera).pack(fill="x")

        # Right display: live top, mask bottom
        live_box = ttk.LabelFrame(right, text="HINH ANH THAT - LIVE VIEW", padding=8)
        live_box.grid(row=0, column=0, sticky="nsew", pady=(0, 8))
        live_box.grid_columnconfigure(0, weight=1)
        live_box.grid_rowconfigure(0, weight=1)
        self.live_label = ttk.Label(live_box, text="Dang cho webcam USB...", style="Display.TLabel", anchor="center")
        self.live_label.grid(row=0, column=0, sticky="nsew")

        mask_box = ttk.LabelFrame(right, text="MASK DEN TRANG", padding=8)
        mask_box.grid(row=1, column=0, sticky="nsew")
        mask_box.grid_columnconfigure(0, weight=1)
        mask_box.grid_rowconfigure(0, weight=1)
        self.mask_label = ttk.Label(mask_box, text="Mask", style="Display.TLabel", anchor="center")
        self.mask_label.grid(row=0, column=0, sticky="nsew")

    def _stat_card(self, parent: ttk.Frame, title: str, variable: tk.StringVar, row: int, col: int) -> None:
        card = ttk.Frame(parent, style="Card.TFrame", padding=10)
        card.grid(row=row, column=col, sticky="nsew", padx=4, pady=4)
        ttk.Label(card, text=title, style="CardTitle.TLabel").pack(anchor="center")
        ttk.Label(card, textvariable=variable, style="CardValue.TLabel").pack(anchor="center")

    def restart_camera(self) -> None:
        source_text = self.camera_index_var.get().strip()
        try:
            width = int(self.camera_width_var.get().strip())
            height = int(self.camera_height_var.get().strip())
            fps = int(self.camera_fps_var.get().strip())
        except ValueError:
            messagebox.showwarning("Sai thong so", "Width / Height / FPS phai la so nguyen.")
            return

        camera_source = parse_camera_source(source_text)
        try:
            self.stream.stop()
        except Exception:
            pass

        self.camera_source = camera_source
        self.camera_width = width
        self.camera_height = height
        self.camera_fps = fps
        self.stream = WebcamReader(camera_source, width, height, fps)
        self.stream.start()
        self.status_var.set(f"Da ket noi lai webcam {camera_source}, dang cho khung hinh...")

    def connect_robot(self) -> None:
        ok, msg = self.robot.connect(self.serial_port_var.get(), DEFAULT_SERIAL_BAUD)
        self.serial_status_var.set(msg)
        if not ok and self.serial_port_var.get().strip():
            messagebox.showwarning("Robot serial", msg)

    def start_program(self) -> None:
        if self.reference_contour is None or self.reference_features is None:
            messagebox.showwarning("Chua co mau", "Hay dat vat mau chuan vao ROI va nhan LAY MAU truoc.")
            return
        self.program_running = True
        self.mode_var.set("DANG CHAY")
        self.status_var.set("Dang kiem tra san pham tren bang tai...")
        self.active_session = False
        self.waiting_clear = False
        self.session_votes = []
        self.session_metrics = []
        self.session_coords = []
        self.last_object_coordinate = None
        self.conveyor_paused_by_system = False
        self.system_pause_started_ms = None
        self.total_system_pause_ms = 0
        self.final_point_stop_queue.clear()
        self.final_point_stop_queue_active = False
        self.fail_pick_jobs.clear()
        self.fail_pick_job_seq = 0
        self.robot_available_conveyor_ms = self._conveyor_time_ms()
        self.robot_busy = False
        self.robot_busy_until_ms = 0
        self.last_fail_t_check_real_ms = None
        self.last_fail_t_check_conveyor_ms = None
        self.last_fail_point = None
        ok, msg = self.robot.send(START_CONVEYOR_COMMAND)
        self.serial_status_var.set("Bang tai: dang chay")
        self.timing_var.set("He thong: dang kiem tra lien tuc")

    def stop_program(self) -> None:
        self.program_running = False
        self.mode_var.set("DUNG")
        self.status_var.set("Da dung danh gia. Camera van dang mo.")
        self.active_session = False
        self.waiting_clear = False
        self.session_votes = []
        self.session_metrics = []
        self.session_coords = []
        self.current_present = False
        self.conveyor_paused_by_system = False
        self.system_pause_started_ms = None
        self.total_system_pause_ms = 0
        self.final_point_stop_queue.clear()
        self.final_point_stop_queue_active = False
        self.fail_pick_jobs.clear()
        self.fail_pick_job_seq = 0
        self.robot_available_conveyor_ms = 0
        self.robot_busy = False
        self.robot_busy_until_ms = 0
        self._cancel_pending_robot_commands()
        ok, msg = self.robot.send(STOP_CONVEYOR_COMMAND)
        self.serial_status_var.set("Bang tai: da dung")
        self.timing_var.set("Robot: tam dung")

    def reset_counter(self) -> None:
        self.total_count = 0
        self.ok_count = 0
        self.ng_count = 0
        self.qty_var.set("0")
        self.ok_var.set("0")
        self.ng_var.set("0")
        self.result_var.set("-")
        self.status_var.set("Da reset bo dem.")

    def capture_reference(self) -> None:
        frame = self.stream.get_latest_frame()
        if frame is None:
            messagebox.showerror("Khong co anh", "Chua nhan duoc anh tu camera.")
            return

        x, y, w, h = centered_roi(frame, ROI_W, ROI_H)
        roi = frame[y:y + h, x:x + w].copy()
        candidate, _ = detect_best_candidate(roi, allowed_color=None)

        if candidate is None:
            messagebox.showwarning(
                "Khong thay vat mau",
                "Khong tim thay vat the theo 3 mau mac dinh BLUE / YELLOW / RED.\n"
                "Hay dat mau vao trong ROI, giam loe den trang va tang do tuong phan mau.",
            )
            return

        self.reference_contour = candidate.contour.copy()
        self.reference_features = candidate.features
        self.reference_color = candidate.color_name
        self.sample_var.set(
            f"DA LAY MAU | Mau: {candidate.color_name} | Area: {candidate.features.area:.0f} | "
            f"Fill: {candidate.features.fill_ratio:.2f} | Core: {candidate.features.core_fill_ratio:.2f}"
        )
        self.color_var.set(candidate.color_name)
        self.result_var.set("-")
        self.status_var.set("Da lay mau chuan. Dua vat mau ra khoi zone truoc khi BAT DAU.")
        self.ignore_until_clear = True
        self.active_session = False
        self.waiting_clear = False
        self.session_votes = []
        self.session_metrics = []
        self.session_coords = []
        self.last_object_coordinate = None
        self.current_present = False
        self.last_absence_start = time.monotonic()

    def _begin_session(self, candidate: Candidate) -> None:
        self.active_session = True
        self.waiting_clear = False
        self.session_start_time = self._now_sec()
        self.session_votes = []
        self.session_metrics = []
        self.session_coords = []
        self.session_color = candidate.color_name
        self.session_result_text = "-"
        self.status_var.set(f"Dang quet vat trong {int(SCAN_WINDOW_SEC * 1000)} ms...")

    def _now_sec(self) -> float:
        # Dong ho monotonic dung cho tinh delay thoi gian thuc trong chuong trinh.
        # Khong bi nhay neu dong ho Windows bi chinh gio.
        return time.monotonic()

    def _now_ms(self) -> int:
        # Moc thoi gian thuc noi bo, don vi ms, dung de lap lich lenh robot/bang tai.
        return time.monotonic_ns() // 1_000_000

    def _object_time_to_point_ms(self, point: int) -> int:
        # Thoi gian VAT toi point tinh tu T_check cua chinh vat do:
        # P1=2200 ms, P2=4400 ms, P3=6600 ms.
        return int(TIME_AFTER_DECISION_TO_POINT1_MS + (point - 1) * TIME_BETWEEN_PICK_POINTS_MS)

    def _robot_command_delay_to_point_ms(self, point: int) -> int:
        """Delay GUI LENH ROBOT tinh tu T_check.

        Cong thuc dung ve mat thoi gian:
            T_gui = T_check + (thoi_gian_vat_den_point - thoi_gian_robot_den_point)

        Vi vay khong nen chot cung P1=0/P2=2200/P3=4400 neu thoi gian robot
        thay doi theo thuc te. Hay do lai ROBOT_TO_PICK_POINT_MS cho tung point.
        """
        point = max(1, min(LAST_PICK_POINT, int(point)))
        object_time_ms = self._object_time_to_point_ms(point)
        robot_time_ms = int(ROBOT_TO_PICK_POINT_MS.get(point, 0))
        return max(0, object_time_ms - robot_time_ms)

    def _schedule_app_callback(self, delay_ms: int, callback) -> str:
        delay_ms = max(0, int(delay_ms))
        after_id: Optional[str] = None

        def wrapped_callback() -> None:
            if after_id in self.pending_robot_after_ids:
                self.pending_robot_after_ids.remove(after_id)
            callback()

        after_id = self.root.after(delay_ms, wrapped_callback)
        self.pending_robot_after_ids.append(after_id)
        return after_id

    def _schedule_at_realtime_ms(self, due_ms: int, callback) -> str:
        """Hen callback theo moc thoi gian thuc tuyet doi cua chuong trinh.

        due_ms phai la moc monotonic ms, vi du: T_check + delay_can_gui.
        Ham nay tinh delay = due_ms - now ngay luc hen, nen lenh khong bi gui ngay
        neu Point 2/3 can doi 2200/4400 ms.
        """
        delay_ms = max(0, int(due_ms) - self._now_ms())
        return self._schedule_app_callback(delay_ms, callback)

    def _schedule_when_conveyor_reaches_ms(self, target_conveyor_ms: int, callback) -> str:
        """Hen theo dong ho bang tai, co tu kiem tra lai de khong chay som khi bang tai bi dung.

        Neu bang tai dang/chua tung bi dung, dong ho bang tai gan bang dong ho thuc.
        Khi co nhieu vat lien tiep bi day den Point 3 va bang tai tam dung, dong ho nay dung lai, nen vat phia sau
        khong bi tinh la da toi point khi tren thuc te bang tai dang dung.
        """
        delay_ms = max(0, int(target_conveyor_ms) - self._conveyor_time_ms())

        def guarded_callback() -> None:
            if not self.program_running:
                return
            remaining_ms = int(target_conveyor_ms) - self._conveyor_time_ms()
            if remaining_ms > 3:
                self._schedule_app_callback(remaining_ms, guarded_callback)
                return
            callback()

        return self._schedule_app_callback(delay_ms, guarded_callback)

    def _cancel_pending_robot_commands(self) -> None:
        for after_id in list(self.pending_robot_after_ids):
            try:
                self.root.after_cancel(after_id)
            except Exception:
                pass
        self.pending_robot_after_ids.clear()

    def _conveyor_time_ms(self, real_ms: Optional[int] = None) -> int:
        """Dong ho bang tai: tang khi bang tai chay, dung lai khi he thong tam dung.

        Ly do can dong ho nay: neu co nhieu vat lien tiep bi day den Point 3, lan dung bang tai dau tien
        se lam cac vat phia sau bi tre lai. Tinh theo time.time() don thuan se lam lenh sau bi som.
        """
        if real_ms is None:
            real_ms = self._now_ms()
        conveyor_ms = int(real_ms) - int(self.total_system_pause_ms)
        if self.conveyor_paused_by_system and self.system_pause_started_ms is not None:
            conveyor_ms -= max(0, int(real_ms) - int(self.system_pause_started_ms))
        return conveyor_ms

    def _show_robot_picking_actual(self) -> None:
        """Chi hien thi robot dang gap khi lenh gap da duoc gui that.

        Ham nay khong khoa camera, khong dung luong kiem tra, khong doi robot san sang.
        Neu co lenh gap moi den gan nhau, timer cu khong duoc phep xoa trang thai cua lenh moi.
        """
        self.robot_status_seq += 1
        seq = self.robot_status_seq
        self.serial_status_var.set("Robot: dang gap san pham loi")
        self.timing_var.set("Robot: dang gap san pham loi")

        def clear_robot_status() -> None:
            if not self.program_running:
                return
            if seq != self.robot_status_seq:
                return
            if self.conveyor_paused_by_system:
                self.timing_var.set("Bang tai: tam dung de xu ly san pham loi")
            else:
                self.timing_var.set("He thong: dang kiem tra lien tuc")

        self._schedule_app_callback(ROBOT_STATUS_DISPLAY_MS, clear_robot_status)

    def _send_conveyor_start(self) -> None:
        if not self.program_running:
            return

        now_ms = self._now_ms()
        if self.conveyor_paused_by_system and self.system_pause_started_ms is not None:
            self.total_system_pause_ms += max(0, now_ms - int(self.system_pause_started_ms))

        ok, msg = self.robot.send(START_CONVEYOR_COMMAND)
        self.serial_status_var.set("Bang tai: dang chay")
        self.conveyor_paused_by_system = False
        self.system_pause_started_ms = None
        self.timing_var.set("He thong: dang kiem tra lien tuc")

    def _send_conveyor_stop(self) -> None:
        if not self.program_running:
            return

        if not self.conveyor_paused_by_system:
            self.system_pause_started_ms = self._now_ms()

        ok, msg = self.robot.send(STOP_CONVEYOR_COMMAND)
        self.serial_status_var.set("Bang tai: tam dung")
        self.conveyor_paused_by_system = True
        self.timing_var.set("Bang tai: tam dung de xu ly san pham loi")

    def _enqueue_final_point_stop_pick(self, follower_t_check_ms: int, command: str, prev_check_ms: Optional[int], A_ms: Optional[int]) -> None:
        """Hen dung bang tai cho VAT DI SAU bi day den Point 3 cuoi bang.

        Logic 3 diem:
        - Point 3 la diem cuoi, khong con diem de day tiep.
        - Neu vat truoc da chon Point 3 va vat sau co A < 2200 ms, vat sau van phai xu ly tai Point 3.
        - Khi vat sau den Point 3 thi gui S dung bang tai, gui lenh 3 de robot gap,
          giu bang tai dung trong ROBOT_PICK_CYCLE_MS = 2200 ms, sau do gui B chay lai.

        Moc dung bang tai tinh theo dong ho bang tai, khong tinh theo dong ho thuc don thuan,
        de neu bang tai tung bi tam dung thi vat phia sau khong bi hen dung qua som.
        """
        self.final_point_stop_queue_seq += 1

        follower_t_check_real_ms = int(follower_t_check_ms)
        follower_t_check_conveyor_ms = self._conveyor_time_ms(follower_t_check_real_ms)
        stop_delay_ms = self._object_time_to_point_ms(LAST_PICK_POINT)
        stop_due_conveyor_ms = follower_t_check_conveyor_ms + stop_delay_ms

        self.final_point_stop_queue.append({
            "id": self.final_point_stop_queue_seq,
            "command": command,
            "follower_t_check_real_ms": follower_t_check_real_ms,
            "follower_t_check_conveyor_ms": follower_t_check_conveyor_ms,
            "prev_check_real_ms": None if prev_check_ms is None else int(prev_check_ms),
            "A_ms": None if A_ms is None else int(A_ms),
            "stop_delay_ms": int(stop_delay_ms),
            "target_conveyor_ms": int(stop_due_conveyor_ms),
        })
        self._ensure_final_point_stop_queue_running()

    def _ensure_final_point_stop_queue_running(self) -> None:
        if not self.program_running:
            return
        if self.final_point_stop_queue_active:
            return
        if not self.final_point_stop_queue:
            return
        self.final_point_stop_queue_active = True
        self._schedule_current_final_point_stop_item()

    def _schedule_current_final_point_stop_item(self) -> None:
        if not self.program_running:
            self.final_point_stop_queue_active = False
            return
        if not self.final_point_stop_queue:
            self.final_point_stop_queue_active = False
            return

        item = self.final_point_stop_queue[0]
        item_id = int(item["id"])
        target_conveyor_ms = int(item["target_conveyor_ms"])

        def stop_when_follower_reaches_final_point() -> None:
            if not self.program_running:
                return
            if not self.final_point_stop_queue or int(self.final_point_stop_queue[0]["id"]) != item_id:
                return
            self._handle_final_point_item_at_stop_position(item_id)

        # Hen theo dong ho bang tai de bu tru dung bang tai khi co nhieu vat bi day den Point 3.
        self._schedule_when_conveyor_reaches_ms(target_conveyor_ms, stop_when_follower_reaches_final_point)

    def _handle_final_point_item_at_stop_position(self, item_id: int) -> None:
        if not self.program_running:
            return
        if not self.final_point_stop_queue or int(self.final_point_stop_queue[0]["id"]) != item_id:
            return

        item = self.final_point_stop_queue[0]
        command = str(item["command"])

        # Dung dung luc VAT DI SAU vua cham Point 3, roi gui lenh 3 ngay.
        self._send_conveyor_stop()
        self.robot_busy = True
        self.robot_busy_until_ms = self._now_ms()
        self.timing_var.set("Bang tai: tam dung de gap san pham loi tai Point 3")

        def send_final_point_command_after_busy() -> None:
            if not self.program_running:
                return
            if not self.final_point_stop_queue or int(self.final_point_stop_queue[0]["id"]) != item_id:
                return

            ok, msg = self.robot.send(command)
            self.last_trigger_time = self._now_sec()
            self._show_robot_picking_actual()

            def finish_final_point_pick_cycle() -> None:
                if not self.program_running:
                    return
                if self.final_point_stop_queue and int(self.final_point_stop_queue[0]["id"]) == item_id:
                    self.final_point_stop_queue.pop(0)

                self.robot_busy = False
                self.robot_busy_until_ms = 0

                if self.conveyor_paused_by_system:
                    self._send_conveyor_start()

                # Trong luc bang tai dung, robot da gap xong nhung dong ho bang tai khong tang.
                # Vi vay khi hang doi Point 3 rong, cho phep scheduler moi tinh robot da ranh tai moc conveyor hien tai.
                if not self.final_point_stop_queue:
                    self.robot_available_conveyor_ms = self._conveyor_time_ms()

                self.final_point_stop_queue_active = False
                self._ensure_final_point_stop_queue_running()

            self._schedule_app_callback(ROBOT_PICK_CYCLE_MS, finish_final_point_pick_cycle)

        self._schedule_app_callback(FINAL_POINT_CONSECUTIVE_BUSY_MS, send_final_point_command_after_busy)

    def _has_final_point_stop_pending(self) -> bool:
        """True neu he thong da vao che do qua tai va dang co hang doi dung Point 3."""
        return bool(self.final_point_stop_queue or self.final_point_stop_queue_active or self.conveyor_paused_by_system)

    def _register_fail_pick_job(
        self,
        *,
        t_check_real_ms: int,
        t_check_conveyor_ms: int,
        point: int,
        command: str,
        command_delay_ms: int,
        send_due_conveyor_ms: int,
        object_due_conveyor_ms: int,
        mode: str,
        timing_note: str,
    ) -> int:
        """Luu mot job FAIL vao bang lap lich de debug va ghi chu.

        mode:
            - "moving": gap khi bang tai dang chay, robot nhan lenh theo lich conveyor-time.
            - "stop_at_final": qua tai, vat duoc dua vao hang doi dung tai Point 3.
        """
        self.fail_pick_job_seq += 1
        job_id = self.fail_pick_job_seq
        self.fail_pick_jobs.append({
            "job_id": job_id,
            "t_check_real_ms": int(t_check_real_ms),
            "t_check_conveyor_ms": int(t_check_conveyor_ms),
            "point": int(point),
            "command": str(command),
            "command_delay_ms": int(command_delay_ms),
            "send_due_conveyor_ms": int(send_due_conveyor_ms),
            "object_due_conveyor_ms": int(object_due_conveyor_ms),
            "mode": str(mode),
            "timing_note": timing_note,
        })
        # Giu bang nho gon, tranh phinh RAM khi chay ca buoi.
        if len(self.fail_pick_jobs) > 200:
            self.fail_pick_jobs = self.fail_pick_jobs[-120:]
        return job_id

    def _point_schedule_values(self, t_check_conveyor_ms: int, point: int) -> Tuple[int, int, int]:
        """Tra ve (command_delay, send_due_conveyor, object_due_conveyor) cho point."""
        command_delay_ms = self._robot_command_delay_to_point_ms(point)
        send_due_conveyor_ms = int(t_check_conveyor_ms) + int(command_delay_ms)
        object_due_conveyor_ms = int(t_check_conveyor_ms) + self._object_time_to_point_ms(point)
        return command_delay_ms, send_due_conveyor_ms, object_due_conveyor_ms

    def _schedule_moving_pick_command(
        self,
        *,
        job_id: int,
        point: int,
        command: str,
        target_conveyor_ms: int,
    ) -> None:
        """Hen gui lenh robot theo dong ho bang tai.

        Khac voi hen theo real-time: neu bang tai bi dung truoc khi den moc gui lenh,
        callback se tu doi toi khi bang tai chay lai va dong ho bang tai dat dung moc can gui.
        Neu callback roi vao luc bang tai dang dung, no se doi lai, tranh gui lenh robot qua som.
        """

        def send_pick_command() -> None:
            if not self.program_running:
                return

            # Neu dang dung bang tai de xu ly Point 3, khong gui lenh moving-pick.
            # Cho bang tai chay lai, dong ho conveyor van dung moc target nen lenh se duoc gui dung lai.
            if self.conveyor_paused_by_system:
                self._schedule_app_callback(20, send_pick_command)
                return

            ok, msg = self.robot.send(command)
            self.last_trigger_time = self._now_sec()
            self._show_robot_picking_actual()
            self.robot_busy = True
            self.robot_busy_until_ms = self._now_ms() + ROBOT_MIN_COMMAND_INTERVAL_MS

            def clear_busy_for_job() -> None:
                if not self.program_running:
                    return
                # Chi xoa busy neu khong o trong chu ky dung bang tai Point 3.
                if not self.conveyor_paused_by_system:
                    self.robot_busy = False
                    self.robot_busy_until_ms = 0

            self._schedule_app_callback(ROBOT_MIN_COMMAND_INTERVAL_MS, clear_busy_for_job)

        self._schedule_when_conveyor_reaches_ms(int(target_conveyor_ms), send_pick_command)

    def _choose_pick_job_by_scheduler(self, t_check_ms: int) -> Tuple[int, int, bool, str, Optional[int], Optional[int], int, int]:
        """Chon diem gap bang scheduler nhieu vat FAIL.

        Diem khac logic cu:
        - Khong chi nhin vat FAIL ngay truoc.
        - Moi vat FAIL duoc so voi lich robot da dat truoc do.
        - Neu lenh Point 1/2/3 deu qua som so voi robot_available_conveyor_ms,
          vat se vao hang doi dung bang tai tai Point 3.
        - Khi da co hang doi dung Point 3, cac FAIL moi cung vao hang doi Point 3 de tranh
          tinh sai thoi diem robot do bang tai se bi dung.
        """
        now_real_ms = int(t_check_ms)
        now_conveyor_ms = self._conveyor_time_ms(now_real_ms)

        prev_check_ms = self.last_fail_t_check_real_ms
        prev_check_conveyor_ms = self.last_fail_t_check_conveyor_ms
        A_ms: Optional[int] = None
        if prev_check_conveyor_ms is not None:
            A_ms = max(0, now_conveyor_ms - int(prev_check_conveyor_ms))
        elif prev_check_ms is not None:
            A_ms = max(0, now_conveyor_ms - self._conveyor_time_ms(int(prev_check_ms)))

        # Cap nhat moc FAIL gan nhat de ghi chu A va log; scheduler khong phu thuoc duy nhat vao bien nay.
        self.last_fail_t_check_real_ms = now_real_ms
        self.last_fail_t_check_conveyor_ms = now_conveyor_ms

        # Neu he thong da bi qua tai va co hang doi dung Point 3, tat ca FAIL moi vao hang doi Point 3.
        # Day la cach an toan nhat: khong gui lenh moving-pick trong khi biet truoc bang tai sap dung.
        if self._has_final_point_stop_pending():
            point = LAST_PICK_POINT
            command = PICK_POINT_COMMANDS[point]
            command_delay_ms, send_due_conveyor_ms, object_due_conveyor_ms = self._point_schedule_values(now_conveyor_ms, point)
            timing_note = (
                f"Scheduler QUEUE: da co hang doi/dang dung bang tai tai Point {LAST_PICK_POINT}, "
                f"nen vat FAIL moi duoc dua vao hang doi dung Point {LAST_PICK_POINT}. "
                f"T_check_conveyor={now_conveyor_ms}; "
                f"T_stop_conveyor={object_due_conveyor_ms}; "
                f"A_so_voi_FAIL_truoc={A_ms if A_ms is not None else '-'} ms. "
                f"Khi vat den Point {LAST_PICK_POINT} thi gui S, gui lenh '{command}', "
                f"doi {ROBOT_PICK_CYCLE_MS} ms roi chay bang tai lai."
            )
            job_id = self._register_fail_pick_job(
                t_check_real_ms=now_real_ms,
                t_check_conveyor_ms=now_conveyor_ms,
                point=point,
                command=command,
                command_delay_ms=object_due_conveyor_ms - now_conveyor_ms,
                send_due_conveyor_ms=object_due_conveyor_ms,
                object_due_conveyor_ms=object_due_conveyor_ms,
                mode="stop_at_final",
                timing_note=timing_note,
            )
            self.last_fail_point = point
            return point, object_due_conveyor_ms - now_conveyor_ms, True, timing_note, prev_check_ms, A_ms, job_id, object_due_conveyor_ms

        # Thu Point 1 -> Point 2 -> Point 3. Chon point som nhat ma moc GUI LENH >= luc robot ranh.
        # robot_available_conveyor_ms la lich da dat, khong phai chi trang thai hien tai.
        robot_ready_conveyor_ms = max(int(self.robot_available_conveyor_ms), now_conveyor_ms)
        tried_parts: List[str] = []
        for point in NORMAL_PICK_POINTS:
            command = PICK_POINT_COMMANDS[point]
            command_delay_ms, send_due_conveyor_ms, object_due_conveyor_ms = self._point_schedule_values(now_conveyor_ms, point)
            tried_parts.append(
                f"P{point}:send={send_due_conveyor_ms},object={object_due_conveyor_ms}"
            )
            if send_due_conveyor_ms >= robot_ready_conveyor_ms:
                # Slot hop le: dat lich robot cho job nay.
                self.robot_available_conveyor_ms = send_due_conveyor_ms + ROBOT_MIN_COMMAND_INTERVAL_MS
                timing_note = (
                    f"Scheduler MOVING: chon Point {point}. "
                    f"T_check_conveyor={now_conveyor_ms}; "
                    f"robot_ready_conveyor={robot_ready_conveyor_ms}; "
                    f"lich_thu=[{'; '.join(tried_parts)}]. "
                    f"Gui lenh '{command}' tai conveyor_time={send_due_conveyor_ms} "
                    f"(delay {command_delay_ms} ms tinh tu T_check), "
                    f"vat den Point {point} tai conveyor_time={object_due_conveyor_ms}. "
                    f"Sau khi dat lich, robot_available_conveyor={self.robot_available_conveyor_ms}. "
                    f"A_so_voi_FAIL_truoc={A_ms if A_ms is not None else '-'} ms."
                )
                job_id = self._register_fail_pick_job(
                    t_check_real_ms=now_real_ms,
                    t_check_conveyor_ms=now_conveyor_ms,
                    point=point,
                    command=command,
                    command_delay_ms=command_delay_ms,
                    send_due_conveyor_ms=send_due_conveyor_ms,
                    object_due_conveyor_ms=object_due_conveyor_ms,
                    mode="moving",
                    timing_note=timing_note,
                )
                self.last_fail_point = point
                return point, command_delay_ms, False, timing_note, prev_check_ms, A_ms, job_id, send_due_conveyor_ms

        # Khong con slot moving nao kip: dua vao hang doi Point 3 va dung bang tai khi vat den Point 3.
        point = LAST_PICK_POINT
        command = PICK_POINT_COMMANDS[point]
        command_delay_ms, send_due_conveyor_ms, object_due_conveyor_ms = self._point_schedule_values(now_conveyor_ms, point)
        stop_delay_ms = object_due_conveyor_ms - now_conveyor_ms
        timing_note = (
            f"Scheduler OVERLOAD: Point 1/2/3 deu khong kip vi robot_available_conveyor="
            f"{robot_ready_conveyor_ms}, lich_thu=[{'; '.join(tried_parts)}]. "
            f"Dua vat vao hang doi dung Point {LAST_PICK_POINT}. "
            f"T_check_conveyor={now_conveyor_ms}; T_stop_conveyor={object_due_conveyor_ms}; "
            f"delay_stop={stop_delay_ms} ms. Khi vat den Point {LAST_PICK_POINT}: gui S, "
            f"gui lenh '{command}', doi {ROBOT_PICK_CYCLE_MS} ms roi chay lai. "
            f"A_so_voi_FAIL_truoc={A_ms if A_ms is not None else '-'} ms."
        )
        job_id = self._register_fail_pick_job(
            t_check_real_ms=now_real_ms,
            t_check_conveyor_ms=now_conveyor_ms,
            point=point,
            command=command,
            command_delay_ms=stop_delay_ms,
            send_due_conveyor_ms=object_due_conveyor_ms,
            object_due_conveyor_ms=object_due_conveyor_ms,
            mode="stop_at_final",
            timing_note=timing_note,
        )
        self.last_fail_point = point
        return point, stop_delay_ms, True, timing_note, prev_check_ms, A_ms, job_id, object_due_conveyor_ms

    def _candidate_center_local(self, candidate: Candidate) -> Tuple[float, float]:
        """Tra ve tam vat trong ROI theo pixel, uu tien centroid contour thay vi tam bbox."""
        moment = cv2.moments(candidate.contour)
        if abs(moment.get("m00", 0.0)) > 1e-6:
            cx = float(moment["m10"] / moment["m00"])
            cy = float(moment["m01"] / moment["m00"])
            return cx, cy

        bx, by, bw, bh = candidate.bbox
        return float(bx + bw / 2.0), float(by + bh / 2.0)

    def _candidate_to_robot_coordinate(
        self,
        candidate: Candidate,
        roi_x: int,
        roi_y: int,
        roi_w: int,
        roi_h: int,
        zone_x: int,
        zone_w: int,
    ) -> ObjectCoordinate:
        """Doi tam vat tu pixel camera sang toa do robot XYZ.

        He mac dinh phu hop setup bang tai nam ngang trong anh:
        - X robot la duong pick line co dinh: ROBOT_PICK_X_CM.
        - Y robot lay theo do lech len/xuong cua tam vat so voi tam ROI.
        - Z robot co dinh: ROBOT_PICK_Z_CM.

        Neu camera dat lech/goc nghieng, hieu chuan lai cac hang so ROBOT_* o dau file.
        """
        cx_local, cy_local = self._candidate_center_local(candidate)
        cx_global = float(roi_x) + cx_local
        cy_global = float(roi_y) + cy_local

        roi_center_y = float(roi_y) + float(roi_h) / 2.0
        zone_center_x = float(zone_x) + float(zone_w) / 2.0
        lateral_px = cy_global - roi_center_y
        along_px = cx_global - zone_center_x

        x_cm = ROBOT_PICK_X_CM + along_px * ROBOT_CM_PER_PIXEL_ALONG_IMAGE
        y_cm = ROBOT_PICK_Y_AT_ROI_CENTER_CM + lateral_px * ROBOT_CM_PER_PIXEL_LATERAL
        z_cm = ROBOT_PICK_Z_CM

        return ObjectCoordinate(
            x_cm=float(x_cm),
            y_cm=float(y_cm),
            z_cm=float(z_cm),
            image_cx_px=cx_global,
            image_cy_px=cy_global,
            roi_cx_px=cx_local,
            roi_cy_px=cy_local,
        )

    def _average_session_coordinate(self) -> Optional[ObjectCoordinate]:
        if not self.session_coords:
            return self.last_object_coordinate

        coords = self.session_coords[-max(1, int(COORD_AVERAGE_LAST_N)):]
        n = float(len(coords))
        return ObjectCoordinate(
            x_cm=sum(c.x_cm for c in coords) / n,
            y_cm=sum(c.y_cm for c in coords) / n,
            z_cm=sum(c.z_cm for c in coords) / n,
            image_cx_px=sum(c.image_cx_px for c in coords) / n,
            image_cy_px=sum(c.image_cy_px for c in coords) / n,
            roi_cx_px=sum(c.roi_cx_px for c in coords) / n,
            roi_cy_px=sum(c.roi_cy_px for c in coords) / n,
        )

    def _format_coordinate_pick_command(self, object_no: int, coord: ObjectCoordinate) -> str:
        fmt = f"{{:.{int(COORD_SERIAL_DECIMALS)}f}}"
        return (
            f"{COORDINATE_PICK_COMMAND_PREFIX},{int(object_no)},"
            f"{fmt.format(coord.x_cm)},{fmt.format(coord.y_cm)},{fmt.format(coord.z_cm)}"
        )

    def _schedule_robot_for_ng(self, decision_elapsed_ms: int, t_check_ms: int) -> Tuple[str, int, str]:
        """Gui toa do vat loi sang Arduino, de Arduino tu lap lich gap.

        Ban cu: Python chon point 1/2/3 va hen gio gui lenh.
        Ban moi: PC chi lam vision + doi pixel -> XYZ. Arduino nhan P,id,x,y,z va tu tinh
        thoi diem robot bat dau di/gap dua tren OBJECT_TRAVEL_CAMERA_TO_PICK_MS va
        ROBOT_REACH_TO_COORD_MS trong file .ino.
        """
        if not USE_COORDINATE_PICK_MODE:
            point, command_delay_ms, need_stop_conveyor, timing_note, prev_check_ms, A_ms, job_id, target_conveyor_ms = self._choose_pick_job_by_scheduler(t_check_ms)
            command = PICK_POINT_COMMANDS[point]
            if need_stop_conveyor:
                self._enqueue_final_point_stop_pick(t_check_ms, command, prev_check_ms, A_ms)
                self.timing_var.set("Qua tai FAIL lien tiep: dua vao hang doi Point 3")
                return command, int(command_delay_ms), timing_note
            self.timing_var.set("Phat hien san pham loi, da xep lich robot theo bang scheduler")
            self._schedule_moving_pick_command(
                job_id=job_id,
                point=point,
                command=command,
                target_conveyor_ms=int(target_conveyor_ms),
            )
            return command, int(command_delay_ms), timing_note

        coord = self._average_session_coordinate()
        if coord is None:
            command = "-"
            timing_note = "KHONG DAT nhung khong co toa do hop le de gui robot. Kiem tra lai mask/ROI."
            self.timing_var.set("Loi: khong co toa do vat loi de gui Arduino")
            self.serial_status_var.set("Robot: khong gui duoc toa do - thieu centroid")
            return command, -1, timing_note

        command = self._format_coordinate_pick_command(self.total_count, coord)
        ok, msg = self.robot.send(command)
        self.last_trigger_time = self._now_sec()

        if ok:
            self.serial_status_var.set(
                f"Robot: da gui XYZ #{self.total_count} = ({coord.x_cm:.2f}, {coord.y_cm:.2f}, {coord.z_cm:.2f}) cm"
            )
        else:
            self.serial_status_var.set(msg)

        self.timing_var.set("Phat hien san pham loi: da gui toa do XYZ sang Arduino")
        timing_note = (
            "COORDINATE_MODE: PC phat hien centroid vat loi va gui toa do XYZ sang Arduino. "
            f"cmd='{command}'. Pixel_center=({coord.image_cx_px:.1f},{coord.image_cy_px:.1f}); "
            f"ROI_center=({coord.roi_cx_px:.1f},{coord.roi_cy_px:.1f}); "
            f"XYZ_cm=({coord.x_cm:.2f},{coord.y_cm:.2f},{coord.z_cm:.2f}). "
            f"Arduino tu tinh lich gap voi OBJECT_TRAVEL_CAMERA_TO_PICK_MS={ARDUINO_OBJECT_TRAVEL_CAMERA_TO_PICK_MS} ms "
            f"va ROBOT_REACH_TO_COORD_MS={ARDUINO_ROBOT_REACH_TO_COORD_MS} ms. "
            f"Serial_status='{msg}'."
        )
        return command, 0, timing_note

    def _finalize_session(self) -> None:
        # Lay moc T_check mot lan duy nhat tai thoi diem camera vua ket luan ket qua vat.
        # Khi vat KHONG DAT, PC gui toa do XYZ sang Arduino. Arduino tu tinh lich gap theo dong ho bang tai.
        t_check_ms = self._now_ms()
        t_check_sec = t_check_ms / 1000.0

        if not self.session_votes:
            self.active_session = False
            self.waiting_clear = True
            return

        presence_ms = int((t_check_sec - self.session_start_time) * 1000)
        if presence_ms < int(MIN_VALID_PRESENCE_SEC * 1000):
            self.status_var.set(f"Bo qua nhieu/vat qua nhanh: {presence_ms} ms < {int(MIN_VALID_PRESENCE_SEC * 1000)} ms")
            self.active_session = False
            self.waiting_clear = True
            return

        ok_votes = sum(1 for v in self.session_votes if v)
        passed = ok_votes >= (len(self.session_votes) / 2.0)
        result = "DAT" if passed else "KHONG DAT"

        self.total_count += 1
        if passed:
            self.ok_count += 1
        else:
            self.ng_count += 1

        self.qty_var.set(str(self.total_count))
        self.ok_var.set(str(self.ok_count))
        self.ng_var.set(str(self.ng_count))
        self.result_var.set(result)
        self.color_var.set(self.session_color)

        def avg(key: str) -> float:
            return sum(m[key] for m in self.session_metrics) / len(self.session_metrics)

        trigger_command = "-"
        command_delay_ms = -1
        timing_note = "DAT - khong gui robot."
        decision_elapsed_ms = int((t_check_sec - self.session_start_time) * 1000)
        if not passed:
            trigger_command, command_delay_ms, timing_note = self._schedule_robot_for_ng(decision_elapsed_ms, t_check_ms)

        record = InspectionRecord(
            object_no=self.total_count,
            timestamp=time.strftime("%Y-%m-%d %H:%M:%S"),
            color=self.session_color,
            result=result,
            votes_total=len(self.session_votes),
            votes_ok=ok_votes,
            presence_ms=presence_ms,
            decision_ms=decision_elapsed_ms,
            trigger_command=trigger_command,
            command_delay_ms=command_delay_ms,
            timing_note=timing_note,
            shape_score_avg=avg("shape_score"),
            area_ratio_avg=avg("area_ratio"),
            aspect_diff_avg=avg("aspect_diff"),
            extent_diff_avg=avg("extent_diff"),
            solidity_diff_avg=avg("solidity_diff"),
            circularity_diff_avg=avg("circularity_diff"),
            fill_ratio_diff_avg=avg("fill_ratio_diff"),
            hole_ratio_delta_avg=avg("hole_ratio_delta"),
            core_fill_diff_avg=avg("core_fill_diff"),
            core_hole_delta_avg=avg("core_hole_delta"),
        )
        self.logger.append(record)

        if passed:
            self.status_var.set(f"Vat #{self.total_count}: DAT | san pham dat yeu cau")
        else:
            self.status_var.set(f"Vat #{self.total_count}: KHONG DAT | da dua vao hang cho robot xu ly")

        self.active_session = False
        self.waiting_clear = True

    def process_logic(self, frame: np.ndarray) -> Tuple[np.ndarray, np.ndarray]:
        display = frame.copy()
        x, y, w, h = centered_roi(display, ROI_W, ROI_H)
        roi = display[y:y + h, x:x + w].copy()

        # Zone doc cho bang tai nam ngang.
        zone_w = max(24, int(w * ZONE_W_RATIO))
        zone_x_local = (w - zone_w) // 2
        zone_x = x + zone_x_local
        zone_rect = (zone_x, y, zone_w, h)

        allowed = self.reference_color if self.reference_color else None
        candidate, masks = detect_best_candidate(roi, allowed_color=allowed)
        self.last_candidate = candidate

        if self.reference_color and self.reference_color in masks:
            mask_to_show = masks[self.reference_color]
        elif candidate is not None and candidate.color_name in masks:
            mask_to_show = masks[candidate.color_name]
        else:
            mask_to_show = np.zeros((h, w), dtype=np.uint8)

        self.current_present = False
        overlap_ratio = 0.0
        candidate_coord: Optional[ObjectCoordinate] = None

        # Draw ROI and vertical zone
        cv2.rectangle(display, (x, y), (x + w, y + h), (60, 220, 220), 2)
        cv2.putText(display, "ROI", (x + 8, max(24, y - 8)), cv2.FONT_HERSHEY_SIMPLEX, 0.65, (60, 220, 220), 2)
        cv2.rectangle(display, (zone_x, y), (zone_x + zone_w, y + h), (0, 165, 255), 3)
        cv2.putText(display, "VERTICAL ZONE", (zone_x + 6, y + 25), cv2.FONT_HERSHEY_SIMPLEX, 0.58, (0, 165, 255), 2)

        if candidate is not None:
            bx, by, bw, bh = candidate.bbox
            global_bbox = (x + bx, y + by, bw, bh)
            overlap = intersect_area(global_bbox, zone_rect)
            bbox_area = max(1, bw * bh)
            overlap_ratio = overlap / bbox_area
            self.current_present = overlap_ratio >= MIN_ZONE_OVERLAP_RATIO
            candidate_coord = self._candidate_to_robot_coordinate(candidate, x, y, w, h, zone_x, zone_w)
            self.last_object_coordinate = candidate_coord

            cv2.rectangle(display, (global_bbox[0], global_bbox[1]), (global_bbox[0] + bw, global_bbox[1] + bh), (0, 255, 0), 3)
            cv2.drawContours(roi, [candidate.contour], -1, (0, 255, 0), 2)
            hull = cv2.convexHull(candidate.contour)
            cv2.drawContours(roi, [hull], -1, (255, 80, 80), 1)
            display[y:y + h, x:x + w] = roi

            if candidate_coord is not None:
                cv2.circle(display, (int(candidate_coord.image_cx_px), int(candidate_coord.image_cy_px)), 5, (255, 0, 255), -1)

            cv2.putText(display, f"Color: {candidate.color_name}", (20, 34), cv2.FONT_HERSHEY_SIMPLEX, 0.82, (255, 255, 255), 2)
            cv2.putText(display, f"Area: {candidate.features.area:.0f} | Fill: {candidate.features.fill_ratio:.2f}", (20, 66), cv2.FONT_HERSHEY_SIMPLEX, 0.72, (255, 255, 255), 2)
            cv2.putText(display, f"Zone overlap: {overlap_ratio:.2f}", (20, 96), cv2.FONT_HERSHEY_SIMPLEX, 0.72, (255, 255, 255), 2)
            if candidate_coord is not None:
                cv2.putText(display, f"XYZ cm: {candidate_coord.x_cm:.1f}, {candidate_coord.y_cm:.1f}, {candidate_coord.z_cm:.1f}", (20, 126), cv2.FONT_HERSHEY_SIMPLEX, 0.68, (255, 0, 255), 2)

        now = self._now_sec()

        # Sau khi lay mau, doi vat mau ra khoi zone.
        if self.ignore_until_clear:
            if self.current_present:
                self.last_absence_start = now
                self.status_var.set("Da lay mau. Hay dua vat mau ra khoi vertical zone...")
            else:
                if (now - self.last_absence_start) >= REARM_ABSENCE_SEC:
                    self.ignore_until_clear = False
                    self.status_var.set("San sang. Nhan BAT DAU de kiem tra.")
                else:
                    remain = REARM_ABSENCE_SEC - (now - self.last_absence_start)
                    self.status_var.set(f"Cho zone trong: {remain:.2f}s")
            return display, mask_to_show

        if not self.program_running or self.reference_contour is None or self.reference_features is None:
            if not self.program_running:
                self.mode_var.set("DUNG")
            return display, mask_to_show

        # Re-arm khi vat da ra khoi zone.
        if self.waiting_clear:
            if not self.current_present:
                if (now - self.last_absence_start) >= REARM_ABSENCE_SEC:
                    self.waiting_clear = False
                    self.status_var.set("San sang nhan vat tiep theo.")
            else:
                self.last_absence_start = now
            return display, mask_to_show

        # Bat dau session khi vat vao zone.
        if not self.active_session:
            if self.current_present and candidate is not None:
                self._begin_session(candidate)
            else:
                self.last_absence_start = now

        # Dang session: vote trong 500-700 ms, default 600 ms.
        if self.active_session:
            elapsed = now - self.session_start_time

            if self.current_present and candidate is not None:
                passed, metrics = compare_to_reference(candidate, self.reference_contour, self.reference_features)
                self.session_votes.append(passed)
                self.session_metrics.append(metrics)
                if candidate_coord is not None:
                    self.session_coords.append(candidate_coord)
                self.session_color = candidate.color_name
                self.color_var.set(candidate.color_name)

                provisional = "DAT" if passed else "KHONG DAT"
                color = (0, 255, 0) if passed else (0, 0, 255)
                cv2.putText(display, f"Current: {provisional}", (20, 158), cv2.FONT_HERSHEY_SIMPLEX, 0.82, color, 2)
                cv2.putText(display, f"Scan: {int(elapsed * 1000)} ms / {int(SCAN_WINDOW_SEC * 1000)} ms", (20, 188), cv2.FONT_HERSHEY_SIMPLEX, 0.72, (255, 255, 255), 2)

                if elapsed >= SCAN_WINDOW_SEC:
                    self._finalize_session()

            else:
                # Neu vat roi zone sau khi du >= 500 ms thi van tinh 1 vat.
                if elapsed >= MIN_VALID_PRESENCE_SEC and self.session_votes:
                    self._finalize_session()
                elif elapsed >= MAX_SCAN_WINDOW_SEC:
                    self.status_var.set("Bo qua vat/nhieu do khong du vote hop le.")
                    self.active_session = False
                    self.waiting_clear = True
                    self.last_absence_start = now

        result_text = self.result_var.get()
        if result_text == "DAT":
            cv2.putText(display, "FINAL: PASS", (20, 228), cv2.FONT_HERSHEY_SIMPLEX, 0.95, (0, 255, 0), 2)
        elif result_text == "KHONG DAT":
            cv2.putText(display, "FINAL: FAIL - ROBOT XYZ PICK", (20, 228), cv2.FONT_HERSHEY_SIMPLEX, 0.95, (0, 0, 255), 2)

        cv2.putText(display, f"Count: {self.total_count} | OK: {self.ok_count} | NG: {self.ng_count}", (20, 262), cv2.FONT_HERSHEY_SIMPLEX, 0.75, (255, 255, 255), 2)

        return display, mask_to_show

    def update_display_images(self, display: np.ndarray, mask: np.ndarray) -> None:
        live_w = max(360, self.live_label.winfo_width())
        live_h = max(220, self.live_label.winfo_height())
        mask_w = max(360, self.mask_label.winfo_width())
        mask_h = max(160, self.mask_label.winfo_height())

        live_bgr = fit_image_to_box(display, live_w, live_h)
        mask_bgr = fit_image_to_box(mask_to_bgr(mask), mask_w, mask_h)

        self._photo_live = cv_bgr_to_tk_photo(live_bgr)
        self._photo_mask = cv_bgr_to_tk_photo(mask_bgr)

        if self._photo_live is not None:
            self.live_label.configure(image=self._photo_live, text="")
        if self._photo_mask is not None:
            self.mask_label.configure(image=self._photo_mask, text="")

    def update_loop(self) -> None:
        if self.is_closing:
            return

        frame = self.stream.get_latest_frame()
        if frame is None:
            blank = np.zeros((360, 640, 3), dtype=np.uint8)
            cv2.putText(blank, "Waiting for USB webcam...", (35, 80), cv2.FONT_HERSHEY_SIMPLEX, 0.85, (255, 255, 255), 2)
            mask_blank = np.zeros((220, 640), dtype=np.uint8)
            self.update_display_images(blank, mask_blank)
            cam_msg = self.stream.last_error if getattr(self.stream, "last_error", "") else "Dang cho webcam USB..."
            self.status_var.set(cam_msg)
            self.root.after(80, self.update_loop)
            return

        self.last_frame = frame
        display, mask = self.process_logic(frame)
        self.last_mask = mask
        self.update_display_images(display, mask)

        self.root.after(UPDATE_INTERVAL_MS, self.update_loop)

    def on_exit(self) -> None:
        if self.is_closing:
            return
        self.is_closing = True
        try:
            self._cancel_pending_robot_commands()
        except Exception:
            pass
        try:
            self.robot.send(STOP_CONVEYOR_COMMAND)
        except Exception:
            pass
        try:
            self.robot.close()
        except Exception:
            pass
        try:
            self.stream.stop()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass


def main() -> None:
    root = tk.Tk()
    app = InspectionApp(
        root,
        camera_source=DEFAULT_CAMERA_INDEX,
        camera_width=DEFAULT_CAMERA_WIDTH,
        camera_height=DEFAULT_CAMERA_HEIGHT,
        camera_fps=DEFAULT_CAMERA_FPS,
    )
    root.mainloop()


if __name__ == "__main__":
    main()
