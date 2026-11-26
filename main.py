"""
Sistema Profesional de Monitoreo Ergonómico e Higiene Postural en Tiempo Real (Plano Sagital)
=============================================================================================
Arquitectura modular lista para producción:
- Motor de Visión Artificial: OpenCV + Ultralytics YOLOv8-pose (yolov8n-pose.pt)
- Biomecánica Sagital: FHP (Cuello Adelantado), Protracción Escapular (Hombros Adelantados)
  y Cifosis Torácica / Slouching (Espalda Curva) con filtro EMA (alpha = 0.35),
  calibración anatómica en 1 clic (3 s) y máquina de estados con histéresis (2.5 s).
- Streaming Local y Remoto WAN: Webcam, RTSP, HTTP/MJPEG, túneles TCP/UDP, Tailscale,
  ZeroTier y Ngrok con buffer=1, descarte de frames antiguos y watchdog de reconexión.
- Persistencia Asíncrona: Gestión automatizada de Excel (registro_higiene_postural.xlsx)
  sin bloqueo de hilos y tolerancia a bloqueos de archivo.
- Interfaz Gráfica: CustomTkinter minimalista corporativa (Monitoreo en vivo).

Requisitos: Python 3.10+ (ver requirements.txt)
"""

from __future__ import annotations

import datetime as dt
import math
import os
import platform
import queue
import socket
import subprocess
import sys
import threading
import time
import unicodedata
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urlparse

# Configuración temprana de FFmpeg en OpenCV para baja latencia en RTSP / TCP / UDP WAN
os.environ.setdefault(
    "OPENCV_FFMPEG_CAPTURE_OPTIONS",
    "rtsp_transport;tcp|fflags;nobuffer|flags;low_delay|max_delay;500000|stimeout;5000000",
)

# Registrar rutas de DLL nativas del entorno virtual en Windows (msvc-runtime / PyTorch / OpenCV)
if sys.platform.startswith("win") and hasattr(os, "add_dll_directory"):
    for _dll_dir in (
        sys.prefix,
        os.path.join(sys.prefix, "Scripts"),
        os.path.join(sys.prefix, "Library", "bin"),
    ):
        if os.path.isdir(_dll_dir):
            try:
                os.add_dll_directory(_dll_dir)
                os.environ["PATH"] = _dll_dir + os.pathsep + os.environ.get("PATH", "")
            except Exception:
                pass

try:
    import cv2
    import customtkinter as ctk
    import numpy as np
    import openpyxl
    import pandas as pd
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from PIL import Image, ImageTk
    from tkinter import messagebox
except ModuleNotFoundError as _missing_dep_err:
    _venv_py = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        ".venv",
        "Scripts" if os.name == "nt" else "bin",
        "python.exe" if os.name == "nt" else "python",
    )
    if (
        os.path.exists(_venv_py)
        and os.environ.get("_ERGOSAGITAL_VENV_ACTIVE") != "1"
        and os.path.normcase(os.path.abspath(sys.executable))
        != os.path.normcase(os.path.abspath(_venv_py))
    ):
        _child_env = os.environ.copy()
        _child_env["_ERGOSAGITAL_VENV_ACTIVE"] = "1"
        raise SystemExit(subprocess.call([_venv_py, *sys.argv], env=_child_env))
    sys.stderr.write(
        f"\n[ErgoSagital] Dependencia faltante ({_missing_dep_err}).\n"
        f"Instale los paquetes ejecutando en la carpeta Bioingenieria:\n"
        f"  pip install -r requirements.txt\n\n"
    )
    raise

try:
    import winsound

    HAS_WINSOUND = True
except ImportError:
    HAS_WINSOUND = False


# =============================================================================
# CONSTANTES GLOBALES, RUTAS Y PALETA CORPORATIVA
# =============================================================================

BASE_DIR: str = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILENAME: str = "registro_higiene_postural.xlsx"
EXCEL_FILEPATH: str = os.path.join(BASE_DIR, EXCEL_FILENAME)
YOLO_MODEL_PATH: str = os.path.join(BASE_DIR, "yolov8n-pose.pt")

INCIDENCE_NECK: str = "Cuello Adelantado"
INCIDENCE_BACK: str = "Espalda Curva"
INCIDENCE_SHOULDERS: str = "Hombros Adelantados"
ALL_INCIDENCES: Tuple[str, str, str] = (
    INCIDENCE_NECK,
    INCIDENCE_BACK,
    INCIDENCE_SHOULDERS,
)

SEVERITY_MILD: str = "Leve"
SEVERITY_MODERATE: str = "Moderada"
SEVERITY_CRITICAL: str = "Critica"

EXCEL_COLUMNS: List[str] = [
    "ID_Evento",
    "Fecha",
    "Hora",
    "Tipo_Incidencia",
    "Angulo_Detectado",
    "Umbral_Limite",
    "Duracion_Segundos",
    "Severidad",
]

SESSION_COLUMNS: List[str] = [
    "ID_Sesion",
    "Fecha",
    "Hora_Inicio",
    "Hora_Fin",
    "Duracion_Segundos",
]


class CorporateTheme:
    """Paleta minimalista en tonos azul corporativo, blanco y gris claro."""

    # Navegación lateral
    SIDEBAR_BG = "#0F2942"
    SIDEBAR_CARD = "#173757"
    SIDEBAR_BTN_HOVER = "#1E466E"
    SIDEBAR_BTN_ACTIVE = "#2563EB"
    SIDEBAR_TEXT = "#F8FAFC"
    SIDEBAR_MUTED = "#94A3B8"

    # Superficies principales
    APP_BG = "#F1F5F9"
    CARD_BG = "#FFFFFF"
    CARD_ALT_BG = "#F8FAFC"
    BORDER = "#DCE4EE"

    # Acentos corporativos
    PRIMARY = "#1D4ED8"
    PRIMARY_HOVER = "#1E40AF"
    PRIMARY_LIGHT = "#DBEAFE"
    SECONDARY = "#334155"
    SECONDARY_HOVER = "#1E293B"

    # Tipografía
    TEXT_DARK = "#0F172A"
    TEXT_BODY = "#334155"
    TEXT_MUTED = "#64748B"

    # Estados semánticos ergonómicos (Hex GUI)
    OK_HEX = "#10B981"
    OK_BG = "#DCFCE7"
    OK_TEXT = "#166534"

    WARN_HEX = "#F59E0B"
    WARN_BG = "#FEF3C7"
    WARN_TEXT = "#92400E"

    CRIT_HEX = "#EF4444"
    CRIT_BG = "#FEE2E2"
    CRIT_TEXT = "#991B1B"

    # Colores BGR para renderizado OpenCV sobre el lienzo de video
    OK_BGR = (115, 205, 45)      # Verde esmeralda vivo
    WARN_BGR = (18, 175, 245)    # Ámbar / Amarillo pre-alerta
    CRIT_BGR = (60, 60, 239)     # Rojo incidencia activa
    GUIDE_BGR = (215, 165, 95)   # Azul acero sutil para líneas plomada
    DARK_HUD_BGR = (32, 23, 15)  # Fondo oscuro translúcido HUD


# =============================================================================
# ESTRUCTURAS DE DATOS DE TELEMETRÍA Y MÁQUINA DE ESTADOS
# =============================================================================


@dataclass
class MetricReading:
    """Estado instantáneo de una métrica biomecánica sagital."""

    name: str
    angle_deg: float = 0.0
    raw_angle_deg: float = 0.0
    baseline_offset_deg: float = 0.0
    threshold_deg: float = 20.0
    state: str = "OPTIMO"  # OPTIMO | PRE_ALERTA | INCIDENCIA
    debounce_elapsed_sec: float = 0.0
    active_duration_sec: float = 0.0
    horizontal_shift_pct: float = 0.0


@dataclass
class TelemetrySnapshot:
    """Paquete inmutable enviado desde PostureDetector hacia ErgonomicAppGUI."""

    frame_rgb: Optional[np.ndarray] = None
    connected: bool = False
    reconnecting: bool = False
    connection_label: str = "Detenido"
    stream_fps: float = 0.0
    inference_fps: float = 0.0
    latency_ms: float = 0.0
    person_detected: bool = False
    visible_side: str = "N/D"
    facing_direction: str = "N/D"
    calibrating: bool = False
    calibration_progress: float = 0.0
    status_note: str = "Listo para iniciar monitoreo"
    session_seconds: float = 0.0
    metrics: Dict[str, MetricReading] = field(default_factory=dict)
    active_incidences: List[str] = field(default_factory=list)
    just_triggered_incidence: bool = False
    device_name: str = "CPU"


class IncidenceStateMachine:
    """
    Máquina de estados temporal con ventana de Debounce e Histéresis para una anomalía postural.
    - Evita falsos positivos ante movimientos transitorios (estirarse, beber agua).
    - Soporta umbral de salida con banda muerta (histéresis 88%) para evitar oscilaciones.
    - Registra evento al recuperar postura ergonómica o cada checkpoint continuo.
    """

    def __init__(
        self,
        incidence_type: str,
        threshold_deg: float,
        debounce_sec: float = 2.5,
        checkpoint_interval_sec: float = 20.0,
    ) -> None:
        self.incidence_type = incidence_type
        self.threshold_deg = threshold_deg
        self.debounce_sec = debounce_sec
        self.checkpoint_interval_sec = checkpoint_interval_sec

        self.state: str = "OPTIMO"  # OPTIMO | PRE_ALERTA | INCIDENCIA
        self._exceed_start_ts: Optional[float] = None
        self._incidence_segment_start_ts: Optional[float] = None
        self._total_incidence_start_ts: Optional[float] = None
        self._recovery_candidate_ts: Optional[float] = None
        self._peak_angle_in_segment: float = 0.0
        self._sum_angle_in_segment: float = 0.0
        self._samples_in_segment: int = 0

    def reset(self) -> None:
        """Reinicia todos los temporizadores sin emitir evento."""
        self.state = "OPTIMO"
        self._exceed_start_ts = None
        self._incidence_segment_start_ts = None
        self._total_incidence_start_ts = None
        self._recovery_candidate_ts = None
        self._peak_angle_in_segment = 0.0
        self._sum_angle_in_segment = 0.0
        self._samples_in_segment = 0

    @staticmethod
    def classify_severity(angle_deg: float, threshold_deg: float, duration_sec: float) -> str:
        """Clasifica la severidad clínica según exceso angular y tiempo de exposición."""
        excess = max(0.0, angle_deg - threshold_deg)
        if excess >= 12.5 or duration_sec >= 35.0:
            return SEVERITY_CRITICAL
        if excess >= 5.5 or duration_sec >= 15.0:
            return SEVERITY_MODERATE
        return SEVERITY_MILD

    def update(
        self,
        angle_deg: float,
        now_ts: float,
    ) -> Tuple[str, float, float, bool, Optional[Dict[str, Any]]]:
        """
        Actualiza el estado con el ángulo actual.
        Retorna:
          (estado, seg_debounce, seg_incidencia_activa, recien_disparada, registro_excel_opcional)
        """
        exit_threshold = self.threshold_deg * 0.88
        pre_alert_floor = self.threshold_deg * 0.78
        just_triggered = False
        completed_record: Optional[Dict[str, Any]] = None

        if angle_deg >= self.threshold_deg:
            self._recovery_candidate_ts = None

            if self._exceed_start_ts is None:
                self._exceed_start_ts = now_ts
                self._peak_angle_in_segment = angle_deg
                self._sum_angle_in_segment = angle_deg
                self._samples_in_segment = 1
            else:
                self._peak_angle_in_segment = max(self._peak_angle_in_segment, angle_deg)
                self._sum_angle_in_segment += angle_deg
                self._samples_in_segment += 1

            elapsed_out = now_ts - self._exceed_start_ts

            if self.state != "INCIDENCIA":
                if elapsed_out >= self.debounce_sec:
                    self.state = "INCIDENCIA"
                    just_triggered = True
                    # La duración real incluye la ventana mantenida desde que inició el desvío
                    self._incidence_segment_start_ts = self._exceed_start_ts
                    self._total_incidence_start_ts = self._exceed_start_ts
                else:
                    self.state = "PRE_ALERTA"
            else:
                # Ya está en INCIDENCIA: verificar guardado periódico cada N segundos continuos
                if self._incidence_segment_start_ts is not None:
                    seg_dur = now_ts - self._incidence_segment_start_ts
                    if seg_dur >= self.checkpoint_interval_sec:
                        rep_angle = 0.65 * self._peak_angle_in_segment + 0.35 * (
                            self._sum_angle_in_segment / max(1, self._samples_in_segment)
                        )
                        completed_record = {
                            "tipo": self.incidence_type,
                            "angulo": round(rep_angle, 2),
                            "umbral": round(self.threshold_deg, 2),
                            "duracion": round(seg_dur, 2),
                            "severidad": self.classify_severity(
                                rep_angle, self.threshold_deg, seg_dur
                            ),
                        }
                        # Reiniciar acumulador parcial manteniendo estado INCIDENCIA activo
                        self._incidence_segment_start_ts = now_ts
                        self._peak_angle_in_segment = angle_deg
                        self._sum_angle_in_segment = angle_deg
                        self._samples_in_segment = 1

        else:
            # Ángulo por debajo del umbral límite
            if self.state == "INCIDENCIA":
                # Histéresis de salida: recuperar cuando baje de exit_threshold o se mantenga >= 0.35 s bajo umbral
                recovered = False
                if angle_deg <= exit_threshold:
                    recovered = True
                else:
                    if self._recovery_candidate_ts is None:
                        self._recovery_candidate_ts = now_ts
                    elif (now_ts - self._recovery_candidate_ts) >= 0.35:
                        recovered = True

                if recovered:
                    seg_dur = (
                        now_ts - self._incidence_segment_start_ts
                        if self._incidence_segment_start_ts is not None
                        else 0.0
                    )
                    if seg_dur >= 0.6:
                        rep_angle = 0.65 * self._peak_angle_in_segment + 0.35 * (
                            self._sum_angle_in_segment / max(1, self._samples_in_segment)
                        )
                        completed_record = {
                            "tipo": self.incidence_type,
                            "angulo": round(rep_angle, 2),
                            "umbral": round(self.threshold_deg, 2),
                            "duracion": round(seg_dur, 2),
                            "severidad": self.classify_severity(
                                rep_angle, self.threshold_deg, seg_dur
                            ),
                        }
                    self.reset()
                    if angle_deg >= pre_alert_floor:
                        self.state = "PRE_ALERTA"
            else:
                # Estaba en OPTIMO o PRE_ALERTA: tolerar micro-caída < 0.20 s solo si no bajó de exit_threshold
                if (
                    self._exceed_start_ts is not None
                    and angle_deg > exit_threshold
                    and (self._recovery_candidate_ts is None or (now_ts - self._recovery_candidate_ts) < 0.20)
                ):
                    if self._recovery_candidate_ts is None:
                        self._recovery_candidate_ts = now_ts
                    self.state = "PRE_ALERTA"
                else:
                    self._exceed_start_ts = None
                    self._recovery_candidate_ts = None
                    self._peak_angle_in_segment = 0.0
                    self._sum_angle_in_segment = 0.0
                    self._samples_in_segment = 0
                    self.state = "PRE_ALERTA" if angle_deg >= pre_alert_floor else "OPTIMO"

        debounce_elapsed = (
            min(self.debounce_sec, now_ts - self._exceed_start_ts)
            if (self._exceed_start_ts is not None and self.state != "INCIDENCIA")
            else (self.debounce_sec if self.state == "INCIDENCIA" else 0.0)
        )
        active_dur = (
            (now_ts - self._total_incidence_start_ts)
            if (self.state == "INCIDENCIA" and self._total_incidence_start_ts is not None)
            else 0.0
        )
        return self.state, debounce_elapsed, active_dur, just_triggered, completed_record

    def flush_if_active(self, now_ts: float) -> Optional[Dict[str, Any]]:
        """Cierra y retorna el segmento activo al detener el monitoreo para no perder telemetría."""
        if self.state == "INCIDENCIA" and self._incidence_segment_start_ts is not None:
            seg_dur = now_ts - self._incidence_segment_start_ts
            record = None
            if seg_dur >= 0.8:
                rep_angle = 0.65 * self._peak_angle_in_segment + 0.35 * (
                    self._sum_angle_in_segment / max(1, self._samples_in_segment)
                )
                record = {
                    "tipo": self.incidence_type,
                    "angulo": round(rep_angle, 2),
                    "umbral": round(self.threshold_deg, 2),
                    "duracion": round(seg_dur, 2),
                    "severidad": self.classify_severity(
                        rep_angle, self.threshold_deg, seg_dur
                    ),
                }
            self.reset()
            return record
        self.reset()
        return None


# =============================================================================
# 1. CLASE ExcelManager — PERSISTENCIA AUTOMATIZADA Y ANALÍTICA HISTÓRICA
# =============================================================================


class ExcelManager:
    """
    Gestor automatizado y asíncrono del archivo registro_higiene_postural.xlsx.
    - Verifica/crea el libro Excel con formato corporativo en el directorio raíz al iniciar.
    - Escribe incidencias y sesiones en un hilo trabajador dedicado (0 ms de bloqueo en video/GUI).
    - Tolera bloqueos temporales si el usuario tiene el archivo abierto en Microsoft Excel.
    """

    SHEET_INCIDENCES = "Incidencias"
    SHEET_SESSIONS = "Sesiones"

    def __init__(self, filepath: str = EXCEL_FILEPATH) -> None:
        self.filepath: str = filepath
        self._lock = threading.RLock()
        self._write_queue: "queue.Queue[Optional[Dict[str, Any]]]" = queue.Queue()
        self._pending_incidences: List[List[Any]] = []
        self._pending_sessions: List[List[Any]] = []

        self._df_cache: pd.DataFrame = pd.DataFrame(columns=EXCEL_COLUMNS)
        self._sessions_df_cache: pd.DataFrame = pd.DataFrame(columns=SESSION_COLUMNS)
        self._next_event_idx: int = 1
        self._next_session_idx: int = 1
        self._data_version: int = 0
        self._file_locked_warning: bool = False

        self._ensure_excel_initialized()
        self._load_existing_data()

        self._running: bool = True
        self._worker_thread = threading.Thread(
            target=self._persistence_loop,
            name="ExcelPersistenceWorker",
            daemon=True,
        )
        self._worker_thread.start()

    @property
    def data_version(self) -> int:
        with self._lock:
            return self._data_version

    @property
    def has_pending_lock_warning(self) -> bool:
        with self._lock:
            return self._file_locked_warning

    def _style_header_row(self, ws: Any, columns: List[str], widths: List[int]) -> None:
        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        header_align = Alignment(horizontal="center", vertical="center")
        thin_side = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.append(columns)
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"

        for col_idx, width in enumerate(widths, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align
            cell.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    def _ensure_excel_initialized(self) -> None:
        """Verifica en os.path.dirname(__file__) si existe el Excel; si no, lo crea e inicializa."""
        with self._lock:
            os.makedirs(os.path.dirname(self.filepath), exist_ok=True)
            need_create = not os.path.exists(self.filepath)

            if not need_create:
                try:
                    wb = openpyxl.load_workbook(self.filepath)
                    # Garantizar que la primera hoja tenga las columnas exactas requeridas
                    ws0 = wb.worksheets[0]
                    existing_headers = [
                        ws0.cell(row=1, column=i).value for i in range(1, len(EXCEL_COLUMNS) + 1)
                    ]
                    if existing_headers != EXCEL_COLUMNS:
                        if ws0.max_row <= 1:
                            ws0.delete_rows(1, ws0.max_row)
                            ws0.title = self.SHEET_INCIDENCES
                            self._style_header_row(
                                ws0, EXCEL_COLUMNS, [14, 14, 12, 24, 18, 16, 19, 14]
                            )
                    if self.SHEET_SESSIONS not in wb.sheetnames:
                        ws_ses = wb.create_sheet(title=self.SHEET_SESSIONS)
                        self._style_header_row(
                            ws_ses, SESSION_COLUMNS, [14, 14, 14, 14, 22]
                        )
                    wb.save(self.filepath)
                    wb.close()
                except PermissionError:
                    # El usuario ya tiene el archivo abierto en Excel; leeremos con pandas
                    pass
                except Exception:
                    need_create = True

            if need_create:
                wb = openpyxl.Workbook()
                ws_inc = wb.active
                ws_inc.title = self.SHEET_INCIDENCES
                self._style_header_row(
                    ws_inc, EXCEL_COLUMNS, [14, 14, 12, 24, 18, 16, 19, 14]
                )

                ws_ses = wb.create_sheet(title=self.SHEET_SESSIONS)
                self._style_header_row(
                    ws_ses, SESSION_COLUMNS, [14, 14, 14, 14, 22]
                )

                wb.save(self.filepath)
                wb.close()

    def _load_existing_data(self) -> None:
        """Carga los datos existentes del archivo Excel hacia la caché en memoria."""
        with self._lock:
            try:
                df_inc = pd.read_excel(self.filepath, sheet_name=0, engine="openpyxl")
                for col in EXCEL_COLUMNS:
                    if col not in df_inc.columns:
                        df_inc[col] = pd.Series(dtype="object")
                df_inc = df_inc[EXCEL_COLUMNS].dropna(how="all")
                if not df_inc.empty:
                    df_inc["Fecha"] = df_inc["Fecha"].astype(str).str.slice(0, 10)
                    df_inc["Hora"] = df_inc["Hora"].astype(str).str.slice(0, 8)
                    for num_col in ("Angulo_Detectado", "Umbral_Limite", "Duracion_Segundos"):
                        df_inc[num_col] = pd.to_numeric(df_inc[num_col], errors="coerce").fillna(0.0)
                self._df_cache = df_inc.reset_index(drop=True)

                # Calcular próximo índice numérico de ID_Evento (ej. EVT-0001)
                max_id = 0
                for raw_id in self._df_cache["ID_Evento"].astype(str):
                    digits = "".join(ch for ch in raw_id if ch.isdigit())
                    if digits:
                        max_id = max(max_id, int(digits))
                self._next_event_idx = max(max_id + 1, len(self._df_cache) + 1)
            except Exception:
                self._df_cache = pd.DataFrame(columns=EXCEL_COLUMNS)
                self._next_event_idx = 1

            try:
                df_ses = pd.read_excel(
                    self.filepath, sheet_name=self.SHEET_SESSIONS, engine="openpyxl"
                )
                for col in SESSION_COLUMNS:
                    if col not in df_ses.columns:
                        df_ses[col] = pd.Series(dtype="object")
                df_ses = df_ses[SESSION_COLUMNS].dropna(how="all")
                if not df_ses.empty:
                    df_ses["Fecha"] = df_ses["Fecha"].astype(str).str.slice(0, 10)
                    df_ses["Duracion_Segundos"] = pd.to_numeric(
                        df_ses["Duracion_Segundos"], errors="coerce"
                    ).fillna(0.0)
                self._sessions_df_cache = df_ses.reset_index(drop=True)
                self._next_session_idx = len(self._sessions_df_cache) + 1
            except Exception:
                self._sessions_df_cache = pd.DataFrame(columns=SESSION_COLUMNS)
                self._next_session_idx = 1

            self._data_version += 1

    def reload_from_disk(self) -> None:
        """Recarga el archivo desde disco fusionando cualquier fila pendiente en cola."""
        with self._lock:
            if not self._pending_incidences and not self._pending_sessions:
                self._load_existing_data()

    def log_incidence(
        self,
        tipo_incidencia: str,
        angulo_detectado: float,
        umbral_limite: float,
        duracion_segundos: float,
        severidad: str,
        when: Optional[dt.datetime] = None,
    ) -> str:
        """
        Registra una nueva incidencia postural de forma inmediata en memoria y asíncrona en Excel.
        Retorna el ID_Evento asignado.
        """
        ts = when or dt.datetime.now()
        fecha_str = ts.strftime("%Y-%m-%d")
        hora_str = ts.strftime("%H:%M:%S")

        with self._lock:
            event_id = f"EVT-{self._next_event_idx:04d}"
            self._next_event_idx += 1

            row_dict = {
                "ID_Evento": event_id,
                "Fecha": fecha_str,
                "Hora": hora_str,
                "Tipo_Incidencia": tipo_incidencia,
                "Angulo_Detectado": round(float(angulo_detectado), 2),
                "Umbral_Limite": round(float(umbral_limite), 2),
                "Duracion_Segundos": round(float(duracion_segundos), 2),
                "Severidad": severidad,
            }
            new_df = pd.DataFrame([row_dict], columns=EXCEL_COLUMNS)
            if self._df_cache.empty:
                self._df_cache = new_df
            else:
                self._df_cache = pd.concat([self._df_cache, new_df], ignore_index=True)

            self._data_version += 1

        self._write_queue.put({"kind": "incidence", "row": [row_dict[c] for c in EXCEL_COLUMNS]})
        return event_id

    def log_session(
        self,
        start_dt: dt.datetime,
        end_dt: dt.datetime,
        duration_sec: float,
    ) -> None:
        """Registra una sesión de monitoreo finalizada para cómputo exacto de tiempo monitoreado."""
        if duration_sec < 1.0:
            return
        with self._lock:
            ses_id = f"SES-{self._next_session_idx:04d}"
            self._next_session_idx += 1
            ses_dict = {
                "ID_Sesion": ses_id,
                "Fecha": start_dt.strftime("%Y-%m-%d"),
                "Hora_Inicio": start_dt.strftime("%H:%M:%S"),
                "Hora_Fin": end_dt.strftime("%H:%M:%S"),
                "Duracion_Segundos": round(float(duration_sec), 2),
            }
            new_df = pd.DataFrame([ses_dict], columns=SESSION_COLUMNS)
            if self._sessions_df_cache.empty:
                self._sessions_df_cache = new_df
            else:
                self._sessions_df_cache = pd.concat(
                    [self._sessions_df_cache, new_df], ignore_index=True
                )
            self._data_version += 1

        self._write_queue.put({"kind": "session", "row": [ses_dict[c] for c in SESSION_COLUMNS]})

    def _persistence_loop(self) -> None:
        """Hilo demonio que vuelca filas hacia el archivo .xlsx sin bloquear captura ni interfaz."""
        while self._running:
            try:
                item = self._write_queue.get(timeout=2.5)
                if item is None:
                    self._flush_pending_to_disk()
                    break
                if item["kind"] == "incidence":
                    self._pending_incidences.append(item["row"])
                elif item["kind"] == "session":
                    self._pending_sessions.append(item["row"])

                # Drenar cualquier otro elemento ya disponible para agrupar escrituras I/O
                while True:
                    try:
                        extra = self._write_queue.get_nowait()
                        if extra is None:
                            self._running = False
                            break
                        if extra["kind"] == "incidence":
                            self._pending_incidences.append(extra["row"])
                        elif extra["kind"] == "session":
                            self._pending_sessions.append(extra["row"])
                    except queue.Empty:
                        break

                self._flush_pending_to_disk()
            except queue.Empty:
                if self._pending_incidences or self._pending_sessions:
                    self._flush_pending_to_disk()

    def _flush_pending_to_disk(self) -> None:
        """Escribe lotes pendientes con estilo condicional usando OpenPyXL."""
        if not self._pending_incidences and not self._pending_sessions:
            return

        with self._lock:
            try:
                if not os.path.exists(self.filepath):
                    self._ensure_excel_initialized()

                wb = openpyxl.load_workbook(self.filepath)
                ws_inc = wb.worksheets[0]
                if self.SHEET_SESSIONS in wb.sheetnames:
                    ws_ses = wb[self.SHEET_SESSIONS]
                else:
                    ws_ses = wb.create_sheet(title=self.SHEET_SESSIONS)
                    self._style_header_row(ws_ses, SESSION_COLUMNS, [14, 14, 14, 14, 22])

                thin_side = Side(border_style="thin", color="E2E8F0")
                cell_border = Border(
                    left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
                )
                center_align = Alignment(horizontal="center", vertical="center")
                left_align = Alignment(horizontal="left", vertical="center")
                body_font = Font(name="Calibri", size=10, color="0F172A")

                sev_styles = {
                    SEVERITY_MILD: (
                        PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="854D0E"),
                    ),
                    SEVERITY_MODERATE: (
                        PatternFill(start_color="FFedd5", end_color="FFedd5", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="9A3412"),
                    ),
                    SEVERITY_CRITICAL: (
                        PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="991B1B"),
                    ),
                }

                for inc_row in self._pending_incidences:
                    ws_inc.append(inc_row)
                    r_idx = ws_inc.max_row
                    ws_inc.row_dimensions[r_idx].height = 20
                    for c_idx in range(1, len(EXCEL_COLUMNS) + 1):
                        c = ws_inc.cell(row=r_idx, column=c_idx)
                        c.font = body_font
                        c.border = cell_border
                        c.alignment = left_align if c_idx == 4 else center_align
                        if c_idx in (5, 6, 7):
                            c.number_format = "0.00"
                    sev_val = str(inc_row[7])
                    if sev_val in sev_styles:
                        sev_cell = ws_inc.cell(row=r_idx, column=8)
                        sev_cell.fill, sev_cell.font = sev_styles[sev_val]

                for ses_row in self._pending_sessions:
                    ws_ses.append(ses_row)
                    r_idx = ws_ses.max_row
                    for c_idx in range(1, len(SESSION_COLUMNS) + 1):
                        c = ws_ses.cell(row=r_idx, column=c_idx)
                        c.font = body_font
                        c.border = cell_border
                        c.alignment = center_align

                wb.save(self.filepath)
                wb.close()

                self._pending_incidences.clear()
                self._pending_sessions.clear()
                self._file_locked_warning = False
            except PermissionError:
                # Si el usuario mantiene abierto Excel con bloqueo exclusivo, conservamos la cola
                self._file_locked_warning = True
            except Exception as exc:
                print(f"[ExcelManager] Advertencia al guardar Excel: {exc}", file=sys.stderr)

    def get_filtered_records(
        self,
        fecha_filter: str = "Todas",
        tipo_filter: str = "Todas",
        severidad_filter: str = "Todas",
    ) -> pd.DataFrame:
        """Retorna una copia filtrada del DataFrame de incidencias ordenada de más reciente a más antigua."""
        with self._lock:
            df = self._df_cache.copy()

        if df.empty:
            return df

        fecha_clean = fecha_filter.strip()
        if fecha_clean and fecha_clean not in ("Todas", "Todas las fechas"):
            if fecha_clean == "Hoy":
                target_date = dt.date.today().strftime("%Y-%m-%d")
                df = df[df["Fecha"] == target_date]
            else:
                df = df[df["Fecha"].str.contains(fecha_clean, case=False, na=False)]

        if tipo_filter and tipo_filter != "Todas":
            df = df[df["Tipo_Incidencia"] == tipo_filter]

        if severidad_filter and severidad_filter != "Todas":
            df = df[df["Severidad"] == severidad_filter]

        if not df.empty:
            df = df.iloc[::-1].reset_index(drop=True)
        return df

    def get_available_dates(self) -> List[str]:
        """Obtiene lista de fechas únicas disponibles en el historial para los filtros rápidos."""
        with self._lock:
            if self._df_cache.empty:
                return []
            dates = sorted(self._df_cache["Fecha"].dropna().astype(str).unique().tolist(), reverse=True)
            return dates

    def get_analytics_summary(self, active_session_sec: float = 0.0) -> Dict[str, Any]:
        """
        Calcula todas las métricas KPI y series temporales para el Dashboard de Analítica (Vista 3).
        """
        today_str = dt.date.today().strftime("%Y-%m-%d")
        with self._lock:
            df = self._df_cache.copy()
            ses_df = self._sessions_df_cache.copy()

        persisted_total_sec = (
            float(ses_df["Duracion_Segundos"].sum()) if not ses_df.empty else 0.0
        )
        persisted_today_sec = (
            float(ses_df.loc[ses_df["Fecha"] == today_str, "Duracion_Segundos"].sum())
            if not ses_df.empty
            else 0.0
        )

        total_events = len(df)
        total_bad_posture_sec = (
            float(df["Duracion_Segundos"].sum()) if not df.empty else 0.0
        )

        # Garantizar consistencia si existen registros manuales sin hoja de sesiones previa
        total_monitored_sec = max(
            persisted_total_sec + active_session_sec, total_bad_posture_sec
        )
        today_df = df[df["Fecha"] == today_str] if not df.empty else df
        today_bad_sec = (
            float(today_df["Duracion_Segundos"].sum()) if not today_df.empty else 0.0
        )
        today_monitored_sec = max(
            persisted_today_sec + active_session_sec, today_bad_sec
        )

        per_type: Dict[str, Dict[str, float]] = {}
        for inc_name in ALL_INCIDENCES:
            sub = df[df["Tipo_Incidencia"] == inc_name] if not df.empty else df
            count = int(len(sub))
            dur = float(sub["Duracion_Segundos"].sum()) if not sub.empty else 0.0
            avg_ang = float(sub["Angulo_Detectado"].mean()) if not sub.empty else 0.0
            freq_pct = (count / total_events * 100.0) if total_events > 0 else 0.0
            dur_pct = (
                (dur / total_bad_posture_sec * 100.0)
                if total_bad_posture_sec > 0
                else 0.0
            )
            # Índice compuesto de impacto (50% frecuencia + 50% carga temporal acumulada)
            impact_pct = (
                0.5 * freq_pct + 0.5 * dur_pct if total_events > 0 else 0.0
            )
            per_type[inc_name] = {
                "count": count,
                "duration_sec": dur,
                "avg_angle": avg_ang,
                "freq_pct": freq_pct,
                "dur_pct": dur_pct,
                "impact_pct": impact_pct,
            }

        if total_events > 0:
            dominant_name = max(
                ALL_INCIDENCES,
                key=lambda k: (
                    per_type[k]["impact_pct"],
                    per_type[k]["duration_sec"],
                    per_type[k]["count"],
                ),
            )
            top_by_freq = max(ALL_INCIDENCES, key=lambda k: per_type[k]["count"])
            top_by_dur = max(ALL_INCIDENCES, key=lambda k: per_type[k]["duration_sec"])
        else:
            dominant_name = "Sin incidencias"
            top_by_freq = "N/D"
            top_by_dur = "N/D"

        # Severidad del día
        today_sev_counts = {
            SEVERITY_MILD: int((today_df["Severidad"] == SEVERITY_MILD).sum())
            if not today_df.empty
            else 0,
            SEVERITY_MODERATE: int((today_df["Severidad"] == SEVERITY_MODERATE).sum())
            if not today_df.empty
            else 0,
            SEVERITY_CRITICAL: int((today_df["Severidad"] == SEVERITY_CRITICAL).sum())
            if not today_df.empty
            else 0,
        }

        # Serie temporal: si solo hay 1 fecha, desglosar por hora (HH:00); si hay múltiples fechas, por fecha
        timeline_labels: List[str] = []
        timeline_series: Dict[str, List[int]] = {k: [] for k in ALL_INCIDENCES}
        timeline_mode = "Hora"

        if not df.empty:
            unique_dates = sorted(df["Fecha"].dropna().unique().tolist())
            if len(unique_dates) <= 1:
                timeline_mode = f"Evolución Horaria ({unique_dates[0]})"
                df_temp = df.copy()
                df_temp["Bucket"] = (
                    df_temp["Hora"].astype(str).str.slice(0, 2).fillna("00") + ":00"
                )
                buckets = sorted(df_temp["Bucket"].unique().tolist())
            else:
                timeline_mode = "Evolución Diaria"
                df_temp = df.copy()
                df_temp["Bucket"] = df_temp["Fecha"].astype(str)
                buckets = unique_dates[-12:]  # Últimas 12 jornadas para legibilidad óptima

            timeline_labels = buckets
            for inc_name in ALL_INCIDENCES:
                sub_t = df_temp[df_temp["Tipo_Incidencia"] == inc_name]
                counts_map = sub_t.groupby("Bucket").size().to_dict()
                timeline_series[inc_name] = [int(counts_map.get(b, 0)) for b in buckets]

        ergonomic_score = 100.0
        if total_monitored_sec > 5.0:
            ratio_bad = min(1.0, total_bad_posture_sec / total_monitored_sec)
            ergonomic_score = max(0.0, (1.0 - ratio_bad) * 100.0)

        return {
            "total_events": total_events,
            "total_bad_posture_sec": total_bad_posture_sec,
            "total_monitored_sec": total_monitored_sec,
            "today_events": int(len(today_df)),
            "today_bad_sec": today_bad_sec,
            "today_monitored_sec": today_monitored_sec,
            "today_sev_counts": today_sev_counts,
            "dominant_name": dominant_name,
            "top_by_freq": top_by_freq,
            "top_by_dur": top_by_dur,
            "per_type": per_type,
            "ergonomic_score": ergonomic_score,
            "timeline_labels": timeline_labels,
            "timeline_series": timeline_series,
            "timeline_mode": timeline_mode,
        }

    def open_excel_external(self) -> Tuple[bool, str]:
        """Abre el archivo registro_higiene_postural.xlsx en el visor nativo del sistema operativo."""
        if not os.path.exists(self.filepath):
            self._ensure_excel_initialized()
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.filepath)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", self.filepath])
            else:
                subprocess.Popen(["xdg-open", self.filepath])
            return True, "Archivo abierto en visor externo."
        except Exception as exc:
            return False, f"No fue posible abrir el archivo automáticamente: {exc}"

    def shutdown(self, timeout: float = 3.0) -> None:
        """Finaliza ordenadamente el hilo de escritura asegurando persistencia completa."""
        self._running = False
        self._write_queue.put(None)
        if self._worker_thread.is_alive():
            self._worker_thread.join(timeout=timeout)


# =============================================================================
# 2. CLASE RemoteStreamReader — CONECTIVIDAD LOCAL / WAN, BUFFER=1 Y WATCHDOG
# =============================================================================


class _LowLatencyMJPEGClient:
    """
    Cliente HTTP/HTTPS MJPEG nativo de ultra-baja latencia.
    Ideal para flujos remotos vía Ngrok (envía cabecera ngrok-skip-browser-warning),
    Tailscale, ZeroTier o Android IP Webcam (/video) cuando FFmpeg añade buffering.
    Descarta paquetes antiguos en el buffer de red para entregar siempre el JPEG más reciente.
    """

    def __init__(self, url: str, timeout: float = 5.0) -> None:
        self.url = url
        self.timeout = timeout
        self._resp: Optional[Any] = None
        self._buf = bytearray()

    def open(self) -> bool:
        req = urllib.request.Request(
            self.url,
            headers={
                "User-Agent": "ErgonomicSagittalMonitor/1.0",
                "ngrok-skip-browser-warning": "true",
                "Connection": "keep-alive",
                "Cache-Control": "no-cache, no-store",
            },
        )
        try:
            self._resp = urllib.request.urlopen(req, timeout=self.timeout)
            ctype = str(self._resp.headers.get("Content-Type", "")).lower()
            if "text/html" in ctype:
                self.close()
                return False
            return True
        except Exception:
            self.close()
            return False

    def read_latest_frame(self) -> Tuple[bool, Optional[np.ndarray]]:
        if self._resp is None:
            return False, None
        try:
            # Leer bloques hasta encontrar al menos un frame JPEG completo; si hay varios en el
            # buffer de recepción TCP, decodificar únicamente el ÚLTIMO para eliminar latencia.
            for _ in range(96):
                chunk = self._resp.read(16384)
                if not chunk:
                    return False, None
                self._buf.extend(chunk)

                last_end = self._buf.rfind(b"\xff\xd9")
                if last_end != -1:
                    last_start = self._buf.rfind(b"\xff\xd8", 0, last_end)
                    if last_start != -1:
                        jpg_bytes = bytes(self._buf[last_start : last_end + 2])
                        # Descartar todo lo anterior para mantener memoria y latencia al mínimo
                        del self._buf[: last_end + 2]
                        arr = np.frombuffer(jpg_bytes, dtype=np.uint8)
                        frame = cv2.imdecode(arr, cv2.IMREAD_COLOR)
                        if frame is not None and frame.size > 0:
                            return True, frame
                    else:
                        del self._buf[: last_end + 2]

                # Protección de memoria ante flujos malformados
                if len(self._buf) > 4 * 1024 * 1024:
                    self._buf.clear()
                    return False, None
            return False, None
        except Exception:
            return False, None

    def close(self) -> None:
        if self._resp is not None:
            try:
                self._resp.close()
            except Exception:
                pass
            self._resp = None
        self._buf.clear()


class RemoteStreamReader:
    """
    Motor asíncrono de captura de video local y remoto (WAN / redes Wi-Fi distintas):
    - Soporta Webcam local (0, 1...), RTSP, HTTP/MJPEG, túneles TCP/UDP, SRT, WebRTC bridges,
      Tailscale, ZeroTier, Ngrok y redirección de puertos DDNS.
    - Configura cv2.CAP_PROP_BUFFERSIZE = 1 y ejecuta un hilo drenador continuo que descarta
      frames antiguos, entregando siempre el último frame en tiempo real estricto.
    - Incorpora Watchdog de reconexión automática ante microcortes de red o caída del túnel.
    """

    WATCHDOG_TIMEOUT_SEC: float = 4.5

    def __init__(self) -> None:
        self._source_raw: str = "0"
        self._running: bool = False
        self._connected: bool = False
        self._reconnecting: bool = False
        self._status_text: str = "Detenido"

        self._frame_lock = threading.Lock()
        self._frame_ready_event = threading.Event()
        self._latest_frame: Optional[np.ndarray] = None
        self._latest_seq: int = 0
        self._latest_ts: float = 0.0

        self._stream_fps: float = 0.0
        self._network_rtt_ms: float = 0.0
        self._capture_decode_ms: float = 0.0

        self._capture_thread: Optional[threading.Thread] = None
        self._ping_thread: Optional[threading.Thread] = None

    @property
    def is_running(self) -> bool:
        return self._running

    @property
    def is_connected(self) -> bool:
        return self._connected

    @property
    def is_reconnecting(self) -> bool:
        return self._reconnecting

    @property
    def status_text(self) -> str:
        return self._status_text

    @property
    def stream_fps(self) -> float:
        return self._stream_fps

    @property
    def latency_ms(self) -> float:
        if self._network_rtt_ms > 0.0:
            return self._network_rtt_ms + self._capture_decode_ms
        return self._capture_decode_ms

    @staticmethod
    def _normalize_source(raw: str) -> Tuple[bool, Any, List[str]]:
        """
        Analiza el identificador ingresado por el usuario.
        Retorna (es_camara_local, indice_o_url_primaria, urls_candidatas_fallback).
        """
        cleaned = raw.strip()
        if cleaned == "" or cleaned.isdigit():
            idx = int(cleaned) if cleaned.isdigit() else 0
            return True, idx, []

        # Si el usuario ingresó IP:puerto sin esquema (ej. 100.82.14.9:8080/video), añadir http://
        if "://" not in cleaned:
            cleaned = f"http://{cleaned}"

        candidates = [cleaned]
        parsed = urlparse(cleaned)
        scheme = parsed.scheme.lower()

        # Auto-descubrimiento inteligente para apps móviles comunes (IP Webcam / DroidCam)
        # cuando el usuario pega solo http://100.x.y.z:8080 sin el path /video
        if scheme in ("http", "https") and parsed.path in ("", "/"):
            base = cleaned.rstrip("/")
            candidates.append(f"{base}/video")
            candidates.append(f"{base}/mjpegfeed")
            candidates.append(f"{base}/shot.jpg")
            # Priorizar /video antes que la raíz HTML en puertos típicos de IP Webcam
            candidates = [f"{base}/video", cleaned, f"{base}/mjpegfeed"]

        return False, candidates[0], candidates

    @staticmethod
    def _extract_host_port(url: str) -> Optional[Tuple[str, int]]:
        """Extrae host y puerto para medición no intrusiva de RTT TCP en streams remotos."""
        try:
            parsed = urlparse(url)
            if not parsed.hostname:
                return None
            if parsed.port:
                return parsed.hostname, int(parsed.port)
            default_ports = {
                "http": 80,
                "https": 443,
                "rtsp": 554,
                "rtsps": 322,
                "rtmp": 1935,
            }
            port = default_ports.get(parsed.scheme.lower())
            if port:
                return parsed.hostname, port
        except Exception:
            pass
        return None

    def start(self, source: str) -> None:
        """Inicia la captura asíncrona y el watchdog para la fuente indicada."""
        self.stop()
        self._source_raw = source.strip() or "0"
        self._running = True
        self._connected = False
        self._reconnecting = False
        self._status_text = "Conectando..."
        self._latest_frame = None
        self._latest_seq = 0
        self._stream_fps = 0.0
        self._network_rtt_ms = 0.0
        self._capture_decode_ms = 0.0
        self._frame_ready_event.clear()

        self._capture_thread = threading.Thread(
            target=self._capture_worker,
            name="RemoteStreamCaptureWorker",
            daemon=True,
        )
        self._capture_thread.start()

        is_local, primary, _ = self._normalize_source(self._source_raw)
        if not is_local and isinstance(primary, str):
            self._ping_thread = threading.Thread(
                target=self._rtt_probe_worker,
                args=(primary,),
                name="WANLatencyProbeWorker",
                daemon=True,
            )
            self._ping_thread.start()

    def stop(self) -> None:
        """Detiene limpiamente los hilos de captura y libera descriptores de cámara/red."""
        self._running = False
        self._frame_ready_event.set()
        if self._capture_thread is not None and self._capture_thread.is_alive():
            self._capture_thread.join(timeout=2.5)
        if self._ping_thread is not None and self._ping_thread.is_alive():
            self._ping_thread.join(timeout=1.0)
        self._capture_thread = None
        self._ping_thread = None
        self._connected = False
        self._reconnecting = False
        self._status_text = "Detenido"
        self._stream_fps = 0.0

    def get_latest_frame(
        self, last_seen_seq: int, wait_timeout: float = 0.04
    ) -> Tuple[Optional[np.ndarray], int, float]:
        """
        Obtiene el frame más reciente sin acumular cola.
        Si no ha llegado un frame nuevo desde last_seen_seq, espera hasta wait_timeout segundos.
        """
        if self._latest_seq == last_seen_seq:
            self._frame_ready_event.wait(timeout=wait_timeout)
            self._frame_ready_event.clear()

        with self._frame_lock:
            if self._latest_frame is None or self._latest_seq == last_seen_seq:
                return None, last_seen_seq, self._latest_ts
            return self._latest_frame.copy(), self._latest_seq, self._latest_ts

    def _rtt_probe_worker(self, url: str) -> None:
        """Mide periódicamente el RTT TCP real hacia el dispositivo móvil / túnel WAN."""
        target = self._extract_host_port(url)
        if target is None:
            return
        host, port = target
        while self._running:
            t0 = time.perf_counter()
            try:
                with socket.create_connection((host, port), timeout=1.8):
                    rtt = (time.perf_counter() - t0) * 1000.0
                    # Suavizado ligero de RTT para evitar saltos bruscos en el HUD
                    if self._network_rtt_ms <= 0.0:
                        self._network_rtt_ms = rtt
                    else:
                        self._network_rtt_ms = 0.4 * rtt + 0.6 * self._network_rtt_ms
            except Exception:
                pass

            # Esperar 2.5 s en intervalos cortos para responder rápido a stop()
            for _ in range(25):
                if not self._running:
                    return
                time.sleep(0.1)

    def _open_local_camera(self, cam_index: int) -> Optional[cv2.VideoCapture]:
        """Abre webcam local optimizando el backend según el sistema operativo."""
        backends = (
            [cv2.CAP_DSHOW, cv2.CAP_MSMF, cv2.CAP_ANY]
            if sys.platform.startswith("win")
            else [cv2.CAP_ANY]
        )
        for backend in backends:
            if not self._running:
                return None
            try:
                cap = cv2.VideoCapture(cam_index, backend)
            except Exception:
                cap = None
            if cap is not None and cap.isOpened():
                # Intentar configurar resolución moderada
                try:
                    cap.set(cv2.CAP_PROP_FRAME_WIDTH, 960)
                    cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 540)
                    cap.set(cv2.CAP_PROP_FPS, 30)
                except Exception:
                    pass
                ok, test_frame = cap.read()
                if ok and test_frame is not None and test_frame.size > 0:
                    self._publish_frame(test_frame, 8.0)
                    return cap
            if cap is not None:
                try:
                    cap.release()
                except Exception:
                    pass
        return None

    def _open_network_opencv(self, url: str) -> Optional[cv2.VideoCapture]:
        """Abre stream de red (RTSP, HTTP, TCP, UDP, SRT, WebRTC bridge) con buffer mínimo."""
        # Ajustar transporte FFmpeg según protocolo (UDP directo vs RTSP sobre TCP WAN)
        scheme = urlparse(url).scheme.lower()
        if scheme in ("udp", "rtp"):
            os.environ["OPENCV_FFMPEG_CAPTURE_OPTIONS"] = (
                "fflags;nobuffer|flags;low_delay|max_delay;250000|fifo_size;500000|overrun_nonfatal;1"
            )
        else:
            os.environ["OPENCV_FFMPEG_CAPTURE_OPTIONS"] = (
                "rtsp_transport;tcp|fflags;nobuffer|flags;low_delay|max_delay;400000|stimeout;4500000"
            )

        cap = cv2.VideoCapture(url, cv2.CAP_FFMPEG)
        if cap is not None and cap.isOpened():
            cap.set(cv2.CAP_PROP_BUFFERSIZE, 1)
            t0 = time.perf_counter()
            ok, frame = cap.read()
            dt_ms = (time.perf_counter() - t0) * 1000.0
            if ok and frame is not None and frame.size > 0:
                self._publish_frame(frame, dt_ms)
                return cap
        if cap is not None:
            cap.release()
        return None

    def _publish_frame(self, frame: np.ndarray, decode_ms: float) -> None:
        now = time.perf_counter()
        with self._frame_lock:
            self._latest_frame = frame
            self._latest_seq += 1
            self._latest_ts = now
        self._capture_decode_ms = (
            decode_ms
            if self._capture_decode_ms <= 0.0
            else (0.3 * decode_ms + 0.7 * self._capture_decode_ms)
        )
        self._frame_ready_event.set()

    def _capture_worker(self) -> None:
        """
        Bucle maestro de captura con reconexión automática (Watchdog) y descarte de frames antiguos.
        """
        is_local, primary_src, candidate_urls = self._normalize_source(self._source_raw)
        reconnect_attempt = 0

        while self._running:
            cap: Optional[cv2.VideoCapture] = None
            mjpeg_client: Optional[_LowLatencyMJPEGClient] = None

            if reconnect_attempt > 0:
                self._reconnecting = True
                self._connected = False
                self._status_text = f"Reconectando ({reconnect_attempt})..."
                backoff = min(3.0, 0.8 + 0.6 * reconnect_attempt)
                steps = int(backoff / 0.1)
                for _ in range(max(1, steps)):
                    if not self._running:
                        return
                    time.sleep(0.1)

            # 1. Intentar conexión según tipo de fuente
            if is_local:
                self._status_text = f"Abriendo Webcam {primary_src}..."
                cap = self._open_local_camera(int(primary_src))
            else:
                for cand_url in candidate_urls:
                    if not self._running:
                        return
                    scheme = urlparse(cand_url).scheme.lower()
                    self._status_text = f"Conectando a {scheme.upper()}..."

                    # Para HTTP/HTTPS (IP Webcam / Ngrok / Tailscale), probar cliente MJPEG directo
                    # de baja latencia primero, y usar FFmpeg como respaldo universal (HLS/MP4/WebRTC)
                    if scheme in ("http", "https"):
                        client = _LowLatencyMJPEGClient(cand_url, timeout=4.5)
                        if client.open():
                            t0 = time.perf_counter()
                            ok, first_frame = client.read_latest_frame()
                            if ok and first_frame is not None:
                                self._publish_frame(
                                    first_frame, (time.perf_counter() - t0) * 1000.0
                                )
                                mjpeg_client = client
                                break
                            client.close()

                    cap = self._open_network_opencv(cand_url)
                    if cap is not None:
                        break

            if cap is None and mjpeg_client is None:
                reconnect_attempt += 1
                self._connected = False
                self._reconnecting = True
                self._status_text = "Sin señal — Reintentando..."
                continue

            # Conexión exitosa
            reconnect_attempt = 0
            self._connected = True
            self._reconnecting = False
            self._status_text = (
                f"Webcam Local ({primary_src})" if is_local else "Stream WAN Activo"
            )

            fps_counter = 0
            fps_timer = time.perf_counter()
            last_valid_frame_ts = time.perf_counter()

            # 2. Bucle de lectura en tiempo real estricto con Watchdog
            try:
                while self._running:
                    t_read = time.perf_counter()

                    if mjpeg_client is not None:
                        ok, frame = mjpeg_client.read_latest_frame()
                    elif cap is not None:
                        # Para webcam local se usa read() directo (bloqueante sincronizado con el sensor a 30 FPS)
                        # Para streams de red se usa grab() + retrieve() para descartar buffer
                        if is_local:
                            ok, frame = cap.read()
                        else:
                            ok = cap.grab()
                            if ok:
                                ok, frame = cap.retrieve()
                            else:
                                frame = None
                    else:
                        ok, frame = False, None

                    now = time.perf_counter()
                    if ok and frame is not None and frame.size > 0:
                        decode_ms = (now - t_read) * 1000.0
                        # Limitar el componente de espera natural del sensor (ej. 33 ms a 30 FPS)
                        pipeline_lat_ms = max(1.5, min(decode_ms, 45.0)) if is_local else min(decode_ms, 180.0)
                        self._publish_frame(frame, pipeline_lat_ms)
                        last_valid_frame_ts = now
                        fps_counter += 1

                        elapsed_fps = now - fps_timer
                        if elapsed_fps >= 0.75:
                            inst_fps = fps_counter / elapsed_fps
                            self._stream_fps = (
                                inst_fps
                                if self._stream_fps <= 0.0
                                else (0.45 * inst_fps + 0.55 * self._stream_fps)
                            )
                            fps_counter = 0
                            fps_timer = now
                    else:
                        # Si no llegó frame en esta iteración instantánea, esperar antes de reiniciar la conexión
                        # Tolera caídas momentáneas de frames (jitter de Wi-Fi) hasta WATCHDOG_TIMEOUT_SEC (4.5s)
                        if (now - last_valid_frame_ts) >= self.WATCHDOG_TIMEOUT_SEC:
                            self._connected = False
                            self._reconnecting = True
                            self._status_text = "Microcorte detectado — Reconectando..."
                            reconnect_attempt = 1
                            break
                        time.sleep(0.015)
            finally:
                if cap is not None:
                    try:
                        cap.release()
                    except Exception:
                        pass
                if mjpeg_client is not None:
                    mjpeg_client.close()


# =============================================================================
# 3. CLASE PostureDetector — MOTOR YOLOv8-POSE, BIOMECÁNICA SAGITAL, EMA Y HUD
# =============================================================================


class PostureDetector:
    """
    Motor de visión artificial y biomecánica sagital en hilo independiente:
    - Ejecuta Ultralytics YOLOv8-pose (yolov8n-pose.pt) con aceleración GPU/CPU automática.
    - Detecta orientación lateral (Izquierda / Derecha) sobre Oído, Hombro, Cadera y Rodilla.
    - Suaviza pivotes (x, y) mediante Filtro de Media Móvil Exponencial (EMA, alpha = 0.35).
    - Calcula los 3 ángulos sagitales (FHP, Protracción Escapular, Cifosis/Slouching).
    - Gestiona calibración anatómica en 1 clic (3.0 s) y máquinas de estado con histéresis (2.5 s).
    - Envía snapshots listos para renderizar hacia una cola acotada para 0% congelamiento GUI.
    """

    EMA_ALPHA: float = 0.35
    CALIBRATION_DURATION_SEC: float = 3.0

    # Índices COCO-17 de YOLOv8-pose
    KP_NOSE = 0
    KP_L_EYE, KP_R_EYE = 1, 2
    KP_L_EAR, KP_R_EAR = 3, 4
    KP_L_SHOULDER, KP_R_SHOULDER = 5, 6
    KP_L_HIP, KP_R_HIP = 11, 12
    KP_L_KNEE, KP_R_KNEE = 13, 14

    def __init__(
        self,
        stream_reader: RemoteStreamReader,
        excel_manager: ExcelManager,
        output_queue: "queue.Queue[TelemetrySnapshot]",
    ) -> None:
        self.stream_reader = stream_reader
        self.excel_manager = excel_manager
        self.output_queue = output_queue

        self._config_lock = threading.RLock()
        self._thresholds: Dict[str, float] = {
            INCIDENCE_NECK: 20.0,
            INCIDENCE_SHOULDERS: 14.0,
            INCIDENCE_BACK: 15.0,
        }
        self._debounce_sec: float = 2.5
        self._checkpoint_sec: float = 20.0

        # Offsets anatómicos capturados mediante "Calibración en 1 Clic"
        self._baseline_offsets: Dict[str, float] = {
            INCIDENCE_NECK: 0.0,
            INCIDENCE_SHOULDERS: 0.0,
            INCIDENCE_BACK: 0.0,
        }

        self._state_machines: Dict[str, IncidenceStateMachine] = {
            name: IncidenceStateMachine(
                incidence_type=name,
                threshold_deg=self._thresholds[name],
                debounce_sec=self._debounce_sec,
                checkpoint_interval_sec=self._checkpoint_sec,
            )
            for name in ALL_INCIDENCES
        }

        # Estado EMA de pivotes sagitales
        self._ema_pivots: Dict[str, np.ndarray] = {}
        self._active_side: str = "LEFT"  # LEFT | RIGHT (lado anatómico visible)
        self._facing_sign: float = 1.0   # +1.0 mira hacia derecha (+x), -1.0 mira hacia izquierda (-x)
        self._facing_ema: float = 0.0
        self._last_person_ts: float = 0.0

        # Estado de calibración de 3 segundos
        self._calibrating: bool = False
        self._calib_start_ts: float = 0.0
        self._calib_samples: Dict[str, List[float]] = {k: [] for k in ALL_INCIDENCES}
        self._status_banner: str = "Listo"

        # Modelo YOLO cargado de forma perezosa en el hilo de inferencia
        self._model: Optional[Any] = None
        self._device: str = "cpu"
        self._device_label: str = "CPU"
        self._model_error: Optional[str] = None

        self._running: bool = False
        self._worker_thread: Optional[threading.Thread] = None
        self._session_start_dt: Optional[dt.datetime] = None
        self._session_start_perf: float = 0.0

    # ------------------------- Configuración Dinámica -------------------------

    def set_debounce_seconds(self, seconds: float) -> None:
        val = max(0.5, min(10.0, float(seconds)))
        with self._config_lock:
            self._debounce_sec = val
            for sm in self._state_machines.values():
                sm.debounce_sec = val

    def set_threshold(self, incidence_name: str, threshold_deg: float) -> None:
        val = max(5.0, min(50.0, float(threshold_deg)))
        with self._config_lock:
            if incidence_name in self._thresholds:
                self._thresholds[incidence_name] = val
                self._state_machines[incidence_name].threshold_deg = val

    def get_thresholds(self) -> Dict[str, float]:
        with self._config_lock:
            return dict(self._thresholds)

    def get_baseline_offsets(self) -> Dict[str, float]:
        with self._config_lock:
            return dict(self._baseline_offsets)

    def trigger_one_click_calibration(self) -> Tuple[bool, str]:
        """Inicia la ventana de 3.0 segundos para capturar la postura neutra del usuario."""
        if not self._running:
            return False, "Inicie primero el monitoreo en vivo para calibrar su postura."
        with self._config_lock:
            self._calibrating = True
            self._calib_start_ts = time.perf_counter()
            self._calib_samples = {k: [] for k in ALL_INCIDENCES}
            self._status_banner = "Calibrando postura neutra (mantenga posición erguida 3 s)..."
            for sm in self._state_machines.values():
                sm.reset()
        return True, "Calibración de 3 segundos iniciada."

    def reset_calibration(self) -> None:
        """Restablece los offsets anatómicos a 0.0°."""
        with self._config_lock:
            self._calibrating = False
            for k in ALL_INCIDENCES:
                self._baseline_offsets[k] = 0.0
            for sm in self._state_machines.values():
                sm.reset()
            self._status_banner = "Offsets de calibración restablecidos a 0.0°"

    # ------------------------- Ciclo de Vida del Hilo -------------------------

    def start(self, source: str) -> None:
        """Inicia captura remota/local e hilo de inferencia biomecánica."""
        self.stop()
        self._ema_pivots.clear()
        self._facing_ema = 0.0
        with self._config_lock:
            for sm in self._state_machines.values():
                sm.reset()
            self._calibrating = False
            self._status_banner = "Inicializando motor de visión..."

        self.stream_reader.start(source)
        self._running = True
        self._session_start_dt = dt.datetime.now()
        self._session_start_perf = time.perf_counter()

        self._worker_thread = threading.Thread(
            target=self._inference_loop,
            name="PostureInferenceWorker",
            daemon=True,
        )
        self._worker_thread.start()

    def stop(self) -> None:
        """Detiene inferencia, vuelca incidencias activas y registra duración de sesión."""
        was_running = self._running
        self._running = False
        if self._worker_thread is not None and self._worker_thread.is_alive():
            self._worker_thread.join(timeout=3.0)
        self._worker_thread = None

        self.stream_reader.stop()

        if was_running:
            now_perf = time.perf_counter()
            with self._config_lock:
                for sm in self._state_machines.values():
                    rec = sm.flush_if_active(now_perf)
                    if rec is not None:
                        self.excel_manager.log_incidence(
                            tipo_incidencia=rec["tipo"],
                            angulo_detectado=rec["angulo"],
                            umbral_limite=rec["umbral"],
                            duracion_segundos=rec["duracion"],
                            severidad=rec["severidad"],
                        )
            if self._session_start_dt is not None:
                elapsed = max(0.0, now_perf - self._session_start_perf)
                self.excel_manager.log_session(
                    start_dt=self._session_start_dt,
                    end_dt=dt.datetime.now(),
                    duration_sec=elapsed,
                )
                self._session_start_dt = None

    @property
    def is_running(self) -> bool:
        return self._running

    @property
    def active_session_seconds(self) -> float:
        if not self._running or self._session_start_dt is None:
            return 0.0
        return max(0.0, time.perf_counter() - self._session_start_perf)

    # ------------------------- Carga de YOLOv8-pose -------------------------

    def _ensure_yolo_loaded(self) -> bool:
        if self._model is not None:
            return True
        if self._model_error is not None:
            return False

        try:
            import torch
            from ultralytics import YOLO

            if torch.cuda.is_available():
                self._device = "cuda:0"
                gpu_name = torch.cuda.get_device_name(0)
                self._device_label = f"GPU ({gpu_name[:18]})"
            else:
                self._device = "cpu"
                self._device_label = "CPU (ONNX/PyTorch)"

            self._model = YOLO(YOLO_MODEL_PATH)
            # Inferencia en frío de calentamiento para evitar latencia en el primer frame real
            dummy = np.zeros((320, 320, 3), dtype=np.uint8)
            self._model.predict(
                dummy, device=self._device, imgsz=320, conf=0.35, verbose=False
            )
            self._status_banner = "Monitoreo sagital activo"
            return True
        except Exception as exc:
            self._model_error = f"Error cargando YOLOv8-pose: {exc}"
            self._status_banner = self._model_error
            return False

    # ------------------------- Bucle Principal de Inferencia -------------------------

    def _push_snapshot(self, snapshot: TelemetrySnapshot) -> None:
        """Envía telemetría a la GUI descartando paquetes viejos si la cola está llena."""
        try:
            self.output_queue.put_nowait(snapshot)
        except queue.Full:
            try:
                self.output_queue.get_nowait()
            except queue.Empty:
                pass
            try:
                self.output_queue.put_nowait(snapshot)
            except queue.Full:
                pass

    def _inference_loop(self) -> None:
        # Emitir pantalla de carga inicial mientras se inicializa YOLOv8-pose
        loading_canvas = self._build_placeholder_frame(
            "Inicializando motor YOLOv8-pose (yolov8n-pose.pt)...",
            "Preparando tensores e inferencia en tiempo real",
        )
        self._push_snapshot(
            TelemetrySnapshot(
                frame_rgb=loading_canvas,
                connected=False,
                connection_label="Cargando IA...",
                status_note="Cargando modelo YOLOv8-pose...",
                metrics=self._empty_metrics(),
                device_name=self._device_label,
            )
        )

        if not self._ensure_yolo_loaded():
            err_canvas = self._build_placeholder_frame(
                "Error al inicializar YOLOv8-pose",
                self._model_error or "Verifique instalación de ultralytics y torch",
                is_error=True,
            )
            self._push_snapshot(
                TelemetrySnapshot(
                    frame_rgb=err_canvas,
                    connected=False,
                    connection_label="Error IA",
                    status_note=self._model_error or "Error modelo",
                    metrics=self._empty_metrics(),
                    device_name=self._device_label,
                )
            )
            self._running = False
            return

        last_seq = -1
        inf_fps = 0.0
        inf_count = 0
        inf_timer = time.perf_counter()

        while self._running:
            frame_bgr, seq, _ = self.stream_reader.get_latest_frame(
                last_seq, wait_timeout=0.05
            )
            now_perf = time.perf_counter()
            session_sec = max(0.0, now_perf - self._session_start_perf)

            if frame_bgr is None:
                # Si el stream está totalmente desconectado o reconectando por más de 1 segundo, mostrar pantalla de espera
                if self.stream_reader.is_reconnecting or not self.stream_reader.is_connected:
                    status_str = self.stream_reader.status_text
                    wait_canvas = self._build_placeholder_frame(
                        status_str,
                        "Watchdog activo — Esperando tramas de video en tiempo real (Buffer = 1)",
                        is_warning=self.stream_reader.is_reconnecting,
                    )
                    self._push_snapshot(
                        TelemetrySnapshot(
                            frame_rgb=wait_canvas,
                            connected=self.stream_reader.is_connected,
                            reconnecting=self.stream_reader.is_reconnecting,
                            connection_label=status_str,
                            stream_fps=self.stream_reader.stream_fps,
                            inference_fps=0.0,
                            latency_ms=self.stream_reader.latency_ms,
                            status_note=status_str,
                            session_seconds=session_sec,
                            metrics=self._empty_metrics(),
                            device_name=self._device_label,
                        )
                    )
                time.sleep(0.02)
                continue

            last_seq = seq
            t_inf_start = time.perf_counter()

            # Inferencia YOLOv8-pose optimizada (imgsz=480 equilibra precisión anatómica y altos FPS)
            results = self._model.predict(
                frame_bgr,
                device=self._device,
                imgsz=480,
                conf=0.32,
                iou=0.45,
                verbose=False,
            )

            inf_ms = (time.perf_counter() - t_inf_start) * 1000.0
            inf_count += 1
            if (time.perf_counter() - inf_timer) >= 0.6:
                inst_inf_fps = inf_count / (time.perf_counter() - inf_timer)
                inf_fps = (
                    inst_inf_fps
                    if inf_fps <= 0.0
                    else (0.45 * inst_inf_fps + 0.55 * inf_fps)
                )
                inf_count = 0
                inf_timer = time.perf_counter()

            snapshot = self._process_pose_and_biomechanics(
                frame_bgr=frame_bgr,
                results=results,
                now_ts=time.perf_counter(),
                inf_fps=inf_fps,
                inf_ms=inf_ms,
                session_sec=session_sec,
            )
            self._push_snapshot(snapshot)

    # ------------------------- Extracción, EMA y Biomecánica -------------------------

    def _empty_metrics(self) -> Dict[str, MetricReading]:
        with self._config_lock:
            return {
                name: MetricReading(
                    name=name,
                    threshold_deg=self._thresholds[name],
                    baseline_offset_deg=self._baseline_offsets[name],
                )
                for name in ALL_INCIDENCES
            }

    def _ema_smooth(self, key: str, raw_xy: np.ndarray) -> np.ndarray:
        """Filtro de Media Móvil Exponencial (EMA) con alpha = 0.35 sobre coordenadas (x, y)."""
        if key not in self._ema_pivots:
            self._ema_pivots[key] = raw_xy.astype(np.float64)
        else:
            self._ema_pivots[key] = (
                self.EMA_ALPHA * raw_xy.astype(np.float64)
                + (1.0 - self.EMA_ALPHA) * self._ema_pivots[key]
            )
        return self._ema_pivots[key]

    def _select_primary_person(self, results: Any) -> Optional[np.ndarray]:
        """Selecciona el sujeto principal (mayor área corporal) y retorna matriz (17, 3) [x, y, conf]."""
        if not results or len(results) == 0:
            return None
        r0 = results[0]
        if r0.keypoints is None or r0.keypoints.data is None:
            return None

        kpts_all = r0.keypoints.data.cpu().numpy()
        if kpts_all.ndim != 3 or kpts_all.shape[0] == 0 or kpts_all.shape[1] < 15:
            return None

        if kpts_all.shape[0] == 1 or r0.boxes is None or r0.boxes.xyxy is None:
            return kpts_all[0]

        boxes = r0.boxes.xyxy.cpu().numpy()
        areas = (boxes[:, 2] - boxes[:, 0]) * (boxes[:, 3] - boxes[:, 1])
        best_idx = int(np.argmax(areas))
        return kpts_all[best_idx]

    def _process_pose_and_biomechanics(
        self,
        frame_bgr: np.ndarray,
        results: Any,
        now_ts: float,
        inf_fps: float,
        inf_ms: float,
        session_sec: float,
    ) -> TelemetrySnapshot:
        annotated = frame_bgr.copy()
        person_kpts = self._select_primary_person(results)
        total_latency_ms = self.stream_reader.latency_ms + inf_ms

        if person_kpts is None:
            # Si el usuario desaparece por más de 1.0 s, limpiar caché EMA y pausar contadores
            if (now_ts - self._last_person_ts) > 1.0:
                self._ema_pivots.clear()
            self._draw_top_bar_overlay(
                annotated,
                side_text="Sujeto no detectado — Ubíquese de perfil",
                has_incidence=False,
                has_warning=False,
            )
            frame_rgb = cv2.cvtColor(annotated, cv2.COLOR_BGR2RGB)
            return TelemetrySnapshot(
                frame_rgb=frame_rgb,
                connected=self.stream_reader.is_connected,
                reconnecting=self.stream_reader.is_reconnecting,
                connection_label=self.stream_reader.status_text,
                stream_fps=self.stream_reader.stream_fps,
                inference_fps=inf_fps,
                latency_ms=total_latency_ms,
                person_detected=False,
                visible_side="Buscando...",
                facing_direction="N/D",
                calibrating=self._calibrating,
                status_note="Colóquese en vista lateral (plano sagital) frente a la cámara",
                session_seconds=session_sec,
                metrics=self._empty_metrics(),
                device_name=self._device_label,
            )

        # Evaluar confianza de cadena sagital Izquierda vs Derecha (Oído, Hombro, Cadera, Rodilla)
        left_confs = [
            person_kpts[self.KP_L_EAR, 2],
            person_kpts[self.KP_L_SHOULDER, 2],
            person_kpts[self.KP_L_HIP, 2],
            person_kpts[self.KP_L_KNEE, 2],
        ]
        right_confs = [
            person_kpts[self.KP_R_EAR, 2],
            person_kpts[self.KP_R_SHOULDER, 2],
            person_kpts[self.KP_R_HIP, 2],
            person_kpts[self.KP_R_KNEE, 2],
        ]
        mean_left = float(np.mean(left_confs))
        mean_right = float(np.mean(right_confs))

        # Histéresis de 0.07 para evitar conmutación espuria de lado
        prev_side = self._active_side
        if prev_side == "LEFT" and (mean_right - mean_left) > 0.07:
            self._active_side = "RIGHT"
            self._ema_pivots.clear()
        elif prev_side == "RIGHT" and (mean_left - mean_right) > 0.07:
            self._active_side = "LEFT"
            self._ema_pivots.clear()
        elif not self._ema_pivots:
            self._active_side = "LEFT" if mean_left >= mean_right else "RIGHT"

        if (now_ts - self._last_person_ts) > 1.0:
            self._ema_pivots.clear()
        self._last_person_ts = now_ts

        if self._active_side == "LEFT":
            idx_ear, idx_eye, idx_sho, idx_hip, idx_knee = (
                self.KP_L_EAR,
                self.KP_L_EYE,
                self.KP_L_SHOULDER,
                self.KP_L_HIP,
                self.KP_L_KNEE,
            )
            side_human = "Perfil Izquierdo"
        else:
            idx_ear, idx_eye, idx_sho, idx_hip, idx_knee = (
                self.KP_R_EAR,
                self.KP_R_EYE,
                self.KP_R_SHOULDER,
                self.KP_R_HIP,
                self.KP_R_KNEE,
            )
            side_human = "Perfil Derecho"

        raw_ear = person_kpts[idx_ear]
        raw_eye = person_kpts[idx_eye]
        raw_sho = person_kpts[idx_sho]
        raw_hip = person_kpts[idx_hip]
        raw_knee = person_kpts[idx_knee]
        raw_nose = person_kpts[self.KP_NOSE]

        # Verificar visibilidad mínima de Oído y Hombro para telemetría confiable
        if raw_ear[2] < 0.25 or raw_sho[2] < 0.28:
            self._draw_top_bar_overlay(
                annotated,
                side_text="Pivotes cervicales/hombro ocluidos — Ajuste iluminación/encuadre",
                has_incidence=False,
                has_warning=True,
            )
            return TelemetrySnapshot(
                frame_rgb=cv2.cvtColor(annotated, cv2.COLOR_BGR2RGB),
                connected=self.stream_reader.is_connected,
                reconnecting=self.stream_reader.is_reconnecting,
                connection_label=self.stream_reader.status_text,
                stream_fps=self.stream_reader.stream_fps,
                inference_fps=inf_fps,
                latency_ms=total_latency_ms,
                person_detected=True,
                visible_side=side_human,
                facing_direction="Ajustar encuadre",
                calibrating=self._calibrating,
                status_note="Asegure visibilidad clara del oído, hombro y cadera de perfil",
                session_seconds=session_sec,
                metrics=self._empty_metrics(),
                device_name=self._device_label,
            )

        # Aplicar Filtro EMA (alpha = 0.35) a todos los pivotes visibles
        ear_xy = self._ema_smooth("ear", raw_ear[:2])
        sho_xy = self._ema_smooth("shoulder", raw_sho[:2])

        hip_visible = raw_hip[2] >= 0.25
        if hip_visible:
            hip_xy = self._ema_smooth("hip", raw_hip[:2])
        elif "hip" in self._ema_pivots:
            hip_xy = self._ema_pivots["hip"]
            hip_visible = True
        else:
            # Estimación vertical temporal solo si el escritorio tapa momentáneamente la cadera
            est_torso = max(110.0, abs(sho_xy[1] - ear_xy[1]) * 2.35)
            hip_xy = np.array([sho_xy[0], sho_xy[1] + est_torso], dtype=np.float64)

        knee_visible = raw_knee[2] >= 0.28
        knee_xy: Optional[np.ndarray] = None
        if knee_visible:
            knee_xy = self._ema_smooth("knee", raw_knee[:2])

        # Determinar hacia qué lado de la imagen mira el usuario (+1 Derecha, -1 Izquierda)
        dir_votes = 0.0
        if raw_nose[2] >= 0.30:
            nose_xy = self._ema_smooth("nose", raw_nose[:2])
            dir_votes += 2.0 * np.sign(nose_xy[0] - ear_xy[0])
        if raw_eye[2] >= 0.30:
            eye_xy = self._ema_smooth("eye", raw_eye[:2])
            dir_votes += 1.2 * np.sign(eye_xy[0] - ear_xy[0])
        if knee_xy is not None and abs(knee_xy[0] - hip_xy[0]) > 18.0:
            dir_votes += 1.0 * np.sign(knee_xy[0] - hip_xy[0])

        if abs(dir_votes) > 0.1:
            self._facing_ema = 0.25 * np.sign(dir_votes) + 0.75 * self._facing_ema
        if abs(self._facing_ema) >= 0.15:
            self._facing_sign = 1.0 if self._facing_ema >= 0.0 else -1.0
        else:
            # Respaldo anatómico estándar (cámara no espejada)
            self._facing_sign = -1.0 if self._active_side == "LEFT" else 1.0

        facing_human = "Mirando Derecha (->)" if self._facing_sign > 0 else "Mirando Izquierda (<-)"

        # =====================================================================
        # CÁLCULO BIOMECÁNICO EN PLANO SAGITAL
        # =====================================================================
        neck_dy = max(14.0, float(sho_xy[1] - ear_xy[1]))
        torso_dy = max(35.0, float(hip_xy[1] - sho_xy[1]))
        total_dy = max(50.0, float(hip_xy[1] - ear_xy[1]))

        # 1. Adelantamiento de Cuello (FHP):
        # Ángulo craneovertebral proyectado entre el vector vertical del acromion (hombro) y el trago (oído)
        fhp_dx_ant = float(ear_xy[0] - sho_xy[0]) * self._facing_sign
        raw_fhp_deg = math.degrees(math.atan2(fhp_dx_ant, neck_dy))

        # 2. Hombros Adelantados (Protracción Escapular):
        # Desviación horizontal y angular del hombro respecto a la línea vertical media Cadera -> Base Cervical
        cerv_base_x = 0.70 * float(hip_xy[0]) + 0.30 * float(ear_xy[0])
        cerv_base_y = float(ear_xy[1])
        cerv_base_xy = np.array([cerv_base_x, cerv_base_y], dtype=np.float64)

        interp_t = float(np.clip((hip_xy[1] - sho_xy[1]) / total_dy, 0.0, 1.0))
        midline_x_at_sho = float(hip_xy[0]) + interp_t * (cerv_base_x - float(hip_xy[0]))
        protraction_dx = (float(sho_xy[0]) - midline_x_at_sho) * self._facing_sign
        horiz_shift_pct = (protraction_dx / torso_dy) * 100.0
        scapular_lever = max(25.0, 0.55 * torso_dy)
        raw_shoulders_deg = math.degrees(math.atan2(protraction_dx, scapular_lever))

        # 3. Espalda Curva (Cifosis Torácica / Slouching):
        # Ángulo de inclinación del tronco y flexión cifótica entre Cadera, Hombro y Proyección Cervical
        cerv_proj_xy = np.array(
            [0.55 * float(ear_xy[0]) + 0.45 * float(sho_xy[0]), float(ear_xy[1])],
            dtype=np.float64,
        )
        trunk_dx_ant = float(sho_xy[0] - hip_xy[0]) * self._facing_sign
        trunk_incl_deg = math.degrees(math.atan2(trunk_dx_ant, torso_dy))

        upper_dx_ant = float(cerv_proj_xy[0] - sho_xy[0]) * self._facing_sign
        upper_incl_deg = math.degrees(
            math.atan2(upper_dx_ant, max(14.0, float(sho_xy[1] - cerv_proj_xy[1])))
        )
        kyphotic_flex_deg = max(0.0, upper_incl_deg - trunk_incl_deg)

        if trunk_incl_deg >= 0.0:
            raw_back_deg = trunk_incl_deg + 0.35 * kyphotic_flex_deg
        else:
            # Captura postura sacral deslizada en silla (pelvis adelante + dorso curvado en C)
            raw_back_deg = 0.65 * abs(trunk_incl_deg) + 0.55 * kyphotic_flex_deg

        raw_map = {
            INCIDENCE_NECK: raw_fhp_deg,
            INCIDENCE_SHOULDERS: raw_shoulders_deg,
            INCIDENCE_BACK: raw_back_deg,
        }

        # =====================================================================
        # CALIBRACIÓN EN 1 CLIC (3 SEGUNDOS) Y APLICACIÓN DE OFFSETS
        # =====================================================================
        calib_progress = 0.0
        with self._config_lock:
            is_calibrating = self._calibrating
            if is_calibrating:
                for k in ALL_INCIDENCES:
                    self._calib_samples[k].append(raw_map[k])
                elapsed_cal = now_ts - self._calib_start_ts
                calib_progress = min(1.0, elapsed_cal / self.CALIBRATION_DURATION_SEC)
                if elapsed_cal >= self.CALIBRATION_DURATION_SEC:
                    self._calibrating = False
                    is_calibrating = False
                    if len(self._calib_samples[INCIDENCE_NECK]) >= 6:
                        for k in ALL_INCIDENCES:
                            # Mediana robusta ante posibles micro-movimientos durante los 3 s
                            med_val = float(np.median(self._calib_samples[k]))
                            self._baseline_offsets[k] = float(np.clip(med_val, -20.0, 35.0))
                        self._status_banner = (
                            f"Calibrado OK | Base Cuello {self._baseline_offsets[INCIDENCE_NECK]:+.1f}°, "
                            f"Hombros {self._baseline_offsets[INCIDENCE_SHOULDERS]:+.1f}°, "
                            f"Espalda {self._baseline_offsets[INCIDENCE_BACK]:+.1f}°"
                        )
                    else:
                        self._status_banner = "Calibración incompleta: manténgase visible de perfil"
                    for sm in self._state_machines.values():
                        sm.reset()

            metrics_out: Dict[str, MetricReading] = {}
            active_incidences: List[str] = []
            any_just_triggered = False

            for name in ALL_INCIDENCES:
                offset = self._baseline_offsets[name]
                thresh = self._thresholds[name]
                eff_angle = max(0.0, raw_map[name] - offset)

                if is_calibrating:
                    state, deb_el, act_dur, trig, rec = ("OPTIMO", 0.0, 0.0, False, None)
                else:
                    state, deb_el, act_dur, trig, rec = self._state_machines[name].update(
                        eff_angle, now_ts
                    )

                if trig:
                    any_just_triggered = True
                if state == "INCIDENCIA":
                    active_incidences.append(name)
                if rec is not None:
                    self.excel_manager.log_incidence(
                        tipo_incidencia=rec["tipo"],
                        angulo_detectado=rec["angulo"],
                        umbral_limite=rec["umbral"],
                        duracion_segundos=rec["duracion"],
                        severidad=rec["severidad"],
                    )

                metrics_out[name] = MetricReading(
                    name=name,
                    angle_deg=round(eff_angle, 1),
                    raw_angle_deg=round(raw_map[name], 1),
                    baseline_offset_deg=round(offset, 1),
                    threshold_deg=thresh,
                    state=state,
                    debounce_elapsed_sec=round(deb_el, 2),
                    active_duration_sec=round(act_dur, 1),
                    horizontal_shift_pct=round(max(0.0, horiz_shift_pct), 1)
                    if name == INCIDENCE_SHOULDERS
                    else 0.0,
                )

        # =====================================================================
        # RENDERIZADO DEL ESQUELETO SAGITAL Y TELEMETRÍA EN EL LIENZO DE VIDEO
        # =====================================================================
        self._draw_sagittal_skeleton(
            frame=annotated,
            ear_xy=ear_xy,
            sho_xy=sho_xy,
            hip_xy=hip_xy,
            knee_xy=knee_xy,
            cerv_base_xy=cerv_base_xy,
            cerv_proj_xy=cerv_proj_xy,
            midline_x_at_sho=midline_x_at_sho,
            metrics=metrics_out,
            side_text=f"{side_human}  |  {facing_human}",
            is_calibrating=is_calibrating,
            calib_progress=calib_progress,
        )

        frame_rgb = cv2.cvtColor(annotated, cv2.COLOR_BGR2RGB)
        return TelemetrySnapshot(
            frame_rgb=frame_rgb,
            connected=self.stream_reader.is_connected,
            reconnecting=self.stream_reader.is_reconnecting,
            connection_label=self.stream_reader.status_text,
            stream_fps=self.stream_reader.stream_fps,
            inference_fps=inf_fps,
            latency_ms=total_latency_ms,
            person_detected=True,
            visible_side=side_human,
            facing_direction="Derecha" if self._facing_sign > 0 else "Izquierda",
            calibrating=is_calibrating,
            calibration_progress=calib_progress,
            status_note=self._status_banner,
            session_seconds=session_sec,
            metrics=metrics_out,
            active_incidences=active_incidences,
            just_triggered_incidence=any_just_triggered,
            device_name=self._device_label,
        )

    # ------------------------- Dibujo Vectorial OpenCV -------------------------

    @staticmethod
    def _state_to_bgr(state: str) -> Tuple[int, int, int]:
        if state == "INCIDENCIA":
            return CorporateTheme.CRIT_BGR
        if state == "PRE_ALERTA":
            return CorporateTheme.WARN_BGR
        return CorporateTheme.OK_BGR

    @staticmethod
    def _draw_dashed_line(
        img: np.ndarray,
        pt1: Tuple[int, int],
        pt2: Tuple[int, int],
        color: Tuple[int, int, int],
        thickness: int = 1,
        dash_len: int = 8,
    ) -> None:
        dist = math.hypot(pt2[0] - pt1[0], pt2[1] - pt1[1])
        if dist < 1.0:
            return
        steps = max(2, int(dist / dash_len))
        for i in range(0, steps, 2):
            t0 = i / steps
            t1 = min(1.0, (i + 1) / steps)
            p_start = (
                int(pt1[0] + (pt2[0] - pt1[0]) * t0),
                int(pt1[1] + (pt2[1] - pt1[1]) * t0),
            )
            p_end = (
                int(pt1[0] + (pt2[0] - pt1[0]) * t1),
                int(pt1[1] + (pt2[1] - pt1[1]) * t1),
            )
            cv2.line(img, p_start, p_end, color, thickness, cv2.LINE_AA)

    @staticmethod
    def _draw_degree_badge(
        img: np.ndarray,
        pos: Tuple[int, int],
        label: str,
        deg_val: float,
        color_bgr: Tuple[int, int, int],
    ) -> None:
        """Dibuja etiqueta flotante con símbolo de grados vectorial nítido (sin artefactos UTF-8)."""
        text = f"{label}: {deg_val:.1f}"
        font = cv2.FONT_HERSHEY_SIMPLEX
        scale = 0.48
        thick = 1
        (tw, th), _ = cv2.getTextSize(text, font, scale, thick)

        x, y = pos
        h_img, w_img = img.shape[:2]
        x = max(8, min(x, w_img - tw - 26))
        y = max(th + 14, min(y, h_img - 12))

        overlay = img.copy()
        cv2.rectangle(
            overlay,
            (x - 6, y - th - 7),
            (x + tw + 15, y + 6),
            CorporateTheme.DARK_HUD_BGR,
            -1,
        )
        cv2.addWeighted(overlay, 0.72, img, 0.28, 0, img)
        cv2.rectangle(
            img, (x - 6, y - th - 7), (x + tw + 15, y + 6), color_bgr, 1, cv2.LINE_AA
        )
        cv2.putText(img, text, (x, y), font, scale, (248, 250, 252), thick, cv2.LINE_AA)
        # Símbolo de grado (°) dibujado como micro-círculo anti-aliased
        cv2.circle(img, (x + tw + 6, y - th + 3), 3, color_bgr, 1, cv2.LINE_AA)

    @staticmethod
    def _to_opencv_ascii(text: str) -> str:
        """Normaliza texto UTF-8 a ASCII limpio para cv2.putText (evita signos '?' en OpenCV)."""
        replaced = text.replace("°", " deg").replace("—", "-").replace("•", "|")
        return (
            unicodedata.normalize("NFKD", replaced)
            .encode("ascii", "ignore")
            .decode("ascii")
        )

    def _draw_top_bar_overlay(
        self,
        frame: np.ndarray,
        side_text: str,
        has_incidence: bool,
        has_warning: bool,
    ) -> None:
        h, w = frame.shape[:2]
        overlay = frame.copy()
        bar_color = (
            (35, 30, 155)
            if has_incidence
            else ((20, 95, 145) if has_warning else CorporateTheme.DARK_HUD_BGR)
        )
        cv2.rectangle(overlay, (0, 0), (w, 36), bar_color, -1)
        cv2.addWeighted(overlay, 0.76, frame, 0.24, 0, frame)

        ascii_text = self._to_opencv_ascii(side_text)
        cv2.putText(
            frame,
            f"TELEMETRIA SAGITAL | {ascii_text}",
            (14, 24),
            cv2.FONT_HERSHEY_SIMPLEX,
            0.52,
            (255, 255, 255),
            1,
            cv2.LINE_AA,
        )

    def _draw_sagittal_skeleton(
        self,
        frame: np.ndarray,
        ear_xy: np.ndarray,
        sho_xy: np.ndarray,
        hip_xy: np.ndarray,
        knee_xy: Optional[np.ndarray],
        cerv_base_xy: np.ndarray,
        cerv_proj_xy: np.ndarray,
        midline_x_at_sho: float,
        metrics: Dict[str, MetricReading],
        side_text: str,
        is_calibrating: bool,
        calib_progress: float,
    ) -> None:
        h, w = frame.shape[:2]
        p_ear = (int(ear_xy[0]), int(ear_xy[1]))
        p_sho = (int(sho_xy[0]), int(sho_xy[1]))
        p_hip = (int(hip_xy[0]), int(hip_xy[1]))
        p_cbase = (int(cerv_base_xy[0]), int(cerv_base_xy[1]))
        p_mid_sho = (int(midline_x_at_sho), int(sho_xy[1]))

        col_neck = self._state_to_bgr(metrics[INCIDENCE_NECK].state)
        col_sho = self._state_to_bgr(metrics[INCIDENCE_SHOULDERS].state)
        col_back = self._state_to_bgr(metrics[INCIDENCE_BACK].state)

        has_inc = any(m.state == "INCIDENCIA" for m in metrics.values())
        has_warn = any(m.state == "PRE_ALERTA" for m in metrics.values())

        # 1. Líneas guía plomada vertical (Cadera -> Vertical y Hombro -> Vertical)
        vert_top_sho = (p_sho[0], max(42, p_ear[1] - 25))
        vert_top_hip = (p_hip[0], max(42, p_sho[1] - 20))
        self._draw_dashed_line(frame, p_sho, vert_top_sho, CorporateTheme.GUIDE_BGR, 1, 7)
        self._draw_dashed_line(frame, p_hip, vert_top_hip, CorporateTheme.GUIDE_BGR, 1, 7)
        # Línea media Cadera -> Base Cervical para referencia de protracción escapular
        self._draw_dashed_line(frame, p_hip, p_cbase, (190, 190, 190), 1, 9)

        # 2. Segmento Fémur (Cadera -> Rodilla) si es visible
        if knee_xy is not None:
            p_knee = (int(knee_xy[0]), int(knee_xy[1]))
            cv2.line(frame, p_hip, p_knee, (185, 155, 80), 3, cv2.LINE_AA)
            cv2.circle(frame, p_knee, 6, (255, 255, 255), -1, cv2.LINE_AA)
            cv2.circle(frame, p_knee, 4, (185, 155, 80), -1, cv2.LINE_AA)

        # 3. Segmento Tronco (Cadera -> Hombro -> Proyección Cervical) coloreado por Espalda Curva
        p_cproj = (int(cerv_proj_xy[0]), int(cerv_proj_xy[1]))
        cv2.line(frame, p_hip, p_sho, col_back, 4, cv2.LINE_AA)
        self._draw_dashed_line(frame, p_sho, p_cproj, col_back, 2, 6)

        # 4. Vector horizontal de Protracción Escapular (Línea media -> Acromion)
        if abs(p_sho[0] - p_mid_sho[0]) > 4:
            cv2.line(frame, p_mid_sho, p_sho, col_sho, 3, cv2.LINE_AA)
            cv2.circle(frame, p_mid_sho, 4, col_sho, -1, cv2.LINE_AA)

        # 5. Segmento Craneovertebral (Hombro -> Oído) coloreado por Cuello Adelantado (FHP)
        cv2.line(frame, p_sho, p_ear, col_neck, 4, cv2.LINE_AA)

        # 6. Pivotes anatómicos con halo de alto contraste
        for pt, col in ((p_hip, col_back), (p_sho, col_sho), (p_ear, col_neck)):
            cv2.circle(frame, pt, 8, (255, 255, 255), -1, cv2.LINE_AA)
            cv2.circle(frame, pt, 5, col, -1, cv2.LINE_AA)

        # 7. Etiquetas de grados junto a cada articulación
        offset_x = 18 if self._facing_sign > 0 else -138
        self._draw_degree_badge(
            frame,
            (p_ear[0] + offset_x, p_ear[1] - 6),
            "FHP",
            metrics[INCIDENCE_NECK].angle_deg,
            col_neck,
        )
        self._draw_degree_badge(
            frame,
            (p_sho[0] + offset_x, p_sho[1] + 4),
            "HOMBROS",
            metrics[INCIDENCE_SHOULDERS].angle_deg,
            col_sho,
        )
        mid_trunk_y = int(0.55 * p_sho[1] + 0.45 * p_hip[1])
        self._draw_degree_badge(
            frame,
            (p_hip[0] + offset_x, mid_trunk_y),
            "ESPALDA",
            metrics[INCIDENCE_BACK].angle_deg,
            col_back,
        )

        # 8. Barra superior y alertas visuales
        self._draw_top_bar_overlay(frame, side_text, has_inc, has_warn)

        if has_inc:
            cv2.rectangle(frame, (2, 2), (w - 3, h - 3), CorporateTheme.CRIT_BGR, 4)
            active_str = " | ".join(
                m.name.upper() for m in metrics.values() if m.state == "INCIDENCIA"
            )
            banner_txt = f"ALERTA POSTURAL: {active_str} - CORRIJA SU POSTURA"
            overlay = frame.copy()
            cv2.rectangle(overlay, (0, h - 40), (w, h), (35, 35, 210), -1)
            cv2.addWeighted(overlay, 0.85, frame, 0.15, 0, frame)
            cv2.putText(
                frame,
                banner_txt,
                (16, h - 13),
                cv2.FONT_HERSHEY_SIMPLEX,
                0.55,
                (255, 255, 255),
                2,
                cv2.LINE_AA,
            )

        if is_calibrating:
            bar_w = int((w - 80) * calib_progress)
            overlay = frame.copy()
            cv2.rectangle(overlay, (30, h - 68), (w - 30, h - 18), (45, 28, 12), -1)
            cv2.addWeighted(overlay, 0.85, frame, 0.15, 0, frame)
            cv2.rectangle(frame, (40, h - 36), (w - 40, h - 24), (90, 90, 90), -1)
            cv2.rectangle(frame, (40, h - 36), (40 + bar_w, h - 24), (235, 130, 35), -1)
            cv2.putText(
                frame,
                f"CALIBRANDO POSTURA NEUTRA BASE ({int(calib_progress * 100)}%) - MANTENGASE ERGUIDO",
                (40, h - 45),
                cv2.FONT_HERSHEY_SIMPLEX,
                0.50,
                (255, 255, 255),
                1,
                cv2.LINE_AA,
            )

    @staticmethod
    def _build_placeholder_frame(
        title: str,
        subtitle: str,
        is_error: bool = False,
        is_warning: bool = False,
    ) -> np.ndarray:
        """Genera un lienzo RGB corporativo limpio cuando no hay video activo o está reconectando."""
        canvas = np.full((540, 960, 3), (15, 28, 46), dtype=np.uint8)
        accent = (
            (239, 68, 68)
            if is_error
            else ((245, 158, 11) if is_warning else (37, 99, 235))
        )
        cv2.rectangle(canvas, (180, 195), (780, 345), (24, 43, 69), -1)
        cv2.rectangle(canvas, (180, 195), (780, 345), accent, 2, cv2.LINE_AA)

        clean_title = PostureDetector._to_opencv_ascii(title)
        clean_sub = PostureDetector._to_opencv_ascii(subtitle)

        cv2.putText(
            canvas,
            clean_title[:62],
            (210, 258),
            cv2.FONT_HERSHEY_SIMPLEX,
            0.68,
            (248, 250, 252),
            2,
            cv2.LINE_AA,
        )
        cv2.putText(
            canvas,
            clean_sub[:78],
            (210, 298),
            cv2.FONT_HERSHEY_SIMPLEX,
            0.48,
            (165, 185, 210),
            1,
            cv2.LINE_AA,
        )
        return canvas


# =============================================================================
# 4. CLASE ErgonomicAppGUI — INTERFAZ GRÁFICA CORPORATIVA (3 PESTAÑAS + DASHBOARD)
# =============================================================================


def _format_duration_hms(seconds: float) -> str:
    total = max(0, int(round(seconds)))
    hrs, rem = divmod(total, 3600)
    mins, secs = divmod(rem, 60)
    return f"{hrs:02d}:{mins:02d}:{secs:02d}"


class ErgonomicAppGUI(ctk.CTk):
    """
    Interfaz gráfica principal en CustomTkinter (estética corporativa azul y blanco/gris claro).
    Integra telemetría y monitoreo en vivo desacoplado del hilo de visión mediante queue.Queue:
      - Monitoreo en Vivo (Telemetría Sagital + HUD + Calibración 1 Clic + Streaming WAN)
    """

    SOURCE_PRESETS: Dict[str, str] = {
        "Webcam Local (0)": "0",
        "Webcam USB (1)": "1",
        "Celular Tailscale / HTTP": "http://100.64.0.10:8080/video",
        "Stream RTSP Remoto": "rtsp://usuario:clave@100.64.0.10:8554/live.sdp",
        "Túnel Ngrok / ZeroTier / TCP": "https://tu-tunel.ngrok-free.app/video",
    }

    def __init__(self) -> None:
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        super().__init__()

        self.title("ErgoSagital Pro — Monitoreo Biomecánico e Higiene Postural en Tiempo Real")
        self.geometry("1380x850")
        self.minsize(1140, 720)
        self.configure(fg_color=CorporateTheme.APP_BG)

        # Subsistemas backend desacoplados
        self.telemetry_queue: "queue.Queue[TelemetrySnapshot]" = queue.Queue(maxsize=2)
        self.excel_manager = ExcelManager(EXCEL_FILEPATH)
        self.stream_reader = RemoteStreamReader()
        self.posture_detector = PostureDetector(
            stream_reader=self.stream_reader,
            excel_manager=self.excel_manager,
            output_queue=self.telemetry_queue,
        )

        # Estado de interfaz
        self._is_closing: bool = False
        self._active_tab: str = "live"
        self._last_sound_alert_ts: float = 0.0
        self._current_photo: Optional[ImageTk.PhotoImage] = None
        self._last_rgb_frame: Optional[np.ndarray] = None
        self._ui_timer_id: Optional[str] = None
        self._sound_alert_var = ctk.BooleanVar(value=True)
        self._visual_alert_var = ctk.BooleanVar(value=True)

        # Layout raíz: columna 0 = Sidebar fija, columna 1 = Contenedor dinámico de vistas
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_container()
        self._build_view_live()

        # Renderizar imagen inicial en el canvas de video
        init_img = PostureDetector._build_placeholder_frame(
            "Sistema ErgoSagital Listo",
            "Seleccione Webcam Local o ingrese URL remota (RTSP / HTTP / Tailscale / Ngrok) y pulse Iniciar",
        )
        self._last_rgb_frame = init_img

        self._switch_tab("live")
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # Iniciar bucle reactivo de actualización GUI (30 Hz sin bloqueo)
        self._schedule_ui_tick()

    # =========================================================================
    # BARRA DE NAVEGACIÓN LATERAL
    # =========================================================================

    def _build_sidebar(self) -> None:
        self.sidebar = ctk.CTkFrame(
            self,
            width=250,
            corner_radius=0,
            fg_color=CorporateTheme.SIDEBAR_BG,
        )
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)
        self.sidebar.grid_rowconfigure(6, weight=1)

        # Marca / Cabecera corporativa
        brand_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand_frame.grid(row=0, column=0, padx=20, pady=(26, 18), sticky="ew")

        ctk.CTkLabel(
            brand_frame,
            text="ERGOSAGITAL PRO",
            font=ctk.CTkFont(family="Segoe UI", size=19, weight="bold"),
            text_color="#FFFFFF",
            anchor="w",
        ).pack(fill="x")

        ctk.CTkLabel(
            brand_frame,
            text="Visión Artificial & Biomecánica",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=CorporateTheme.SIDEBAR_MUTED,
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        sep = ctk.CTkFrame(self.sidebar, height=1, fg_color="#23496D")
        sep.grid(row=1, column=0, padx=18, pady=(0, 16), sticky="ew")

        ctk.CTkLabel(
            self.sidebar,
            text="MENÚ PRINCIPAL",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=CorporateTheme.SIDEBAR_MUTED,
            anchor="w",
        ).grid(row=2, column=0, padx=22, pady=(0, 8), sticky="ew")

        self._nav_buttons: Dict[str, ctk.CTkButton] = {}
        nav_items = [
            ("live", "  Monitoreo en Vivo"),
        ]

        for idx, (key, label) in enumerate(nav_items, start=3):
            btn = ctk.CTkButton(
                self.sidebar,
                text=label,
                height=44,
                corner_radius=8,
                anchor="w",
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                fg_color=CorporateTheme.SIDEBAR_BTN_ACTIVE,
                text_color="#FFFFFF",
                hover_color=CorporateTheme.SIDEBAR_BTN_HOVER,
                command=lambda k=key: self._switch_tab(k),
            )
            btn.grid(row=idx, column=0, padx=14, pady=4, sticky="ew")
            self._nav_buttons[key] = btn

        # Tarjeta inferior de estado operativo del sistema
        footer_card = ctk.CTkFrame(
            self.sidebar,
            corner_radius=10,
            fg_color=CorporateTheme.SIDEBAR_CARD,
        )
        footer_card.grid(row=7, column=0, padx=14, pady=18, sticky="ew")

        self.lbl_sidebar_state = ctk.CTkLabel(
            footer_card,
            text="● Estado: En espera",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color="#93C5FD",
            anchor="w",
        )
        self.lbl_sidebar_state.pack(fill="x", padx=12, pady=(10, 2))

        self.lbl_sidebar_device = ctk.CTkLabel(
            footer_card,
            text="Motor IA: YOLOv8n-pose",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=CorporateTheme.SIDEBAR_MUTED,
            anchor="w",
        )
        self.lbl_sidebar_device.pack(fill="x", padx=12, pady=1)

        self.lbl_sidebar_excel = ctk.CTkLabel(
            footer_card,
            text=f"Excel: {EXCEL_FILENAME}",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=CorporateTheme.SIDEBAR_MUTED,
            anchor="w",
        )
        self.lbl_sidebar_excel.pack(fill="x", padx=12, pady=(1, 10))

    def _build_main_container(self) -> None:
        self.main_container = ctk.CTkFrame(self, fg_color=CorporateTheme.APP_BG, corner_radius=0)
        self.main_container.grid(row=0, column=1, sticky="nsew", padx=18, pady=16)
        self.main_container.grid_rowconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(0, weight=1)

    def _switch_tab(self, tab_key: str = "live") -> None:
        self._active_tab = "live"
        for k, btn in self._nav_buttons.items():
            btn.configure(fg_color=CorporateTheme.SIDEBAR_BTN_ACTIVE, text_color="#FFFFFF")

        self.view_live.grid(row=0, column=0, sticky="nsew")
        if self._last_rgb_frame is not None:
            self.after(20, lambda: self._render_frame_on_canvas(self._last_rgb_frame))

    # =========================================================================
    # VISTA 1: MONITOREO EN VIVO (TELEMETRÍA SAGITAL)
    # =========================================================================

    def _build_view_live(self) -> None:
        self.view_live = ctk.CTkFrame(self.main_container, fg_color="transparent")
        self.view_live.grid_columnconfigure(0, weight=1)
        self.view_live.grid_columnconfigure(1, weight=0)
        self.view_live.grid_rowconfigure(1, weight=1)

        # ---- Barra Superior de Conectividad Local / Remota WAN ----
        top_card = ctk.CTkFrame(
            self.view_live,
            fg_color=CorporateTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=CorporateTheme.BORDER,
        )
        top_card.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        top_card.grid_columnconfigure(2, weight=1)

        ctk.CTkLabel(
            top_card,
            text="Fuente de Video:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=CorporateTheme.TEXT_DARK,
        ).grid(row=0, column=0, padx=(14, 6), pady=12)

        self.preset_menu = ctk.CTkOptionMenu(
            top_card,
            values=list(self.SOURCE_PRESETS.keys()),
            width=205,
            height=34,
            fg_color=CorporateTheme.PRIMARY,
            button_color=CorporateTheme.PRIMARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._on_preset_selected,
        )
        self.preset_menu.grid(row=0, column=1, padx=6, pady=12)

        self.entry_stream_url = ctk.CTkEntry(
            top_card,
            height=34,
            placeholder_text="0 (Webcam) | rtsp://... | http://100.x.y.z:8080/video | https://xxx.ngrok-free.app/video",
            font=ctk.CTkFont(family="Consolas", size=12),
            border_color=CorporateTheme.BORDER,
        )
        self.entry_stream_url.grid(row=0, column=2, padx=6, pady=12, sticky="ew")
        self.entry_stream_url.insert(0, "0")

        self.btn_toggle_stream = ctk.CTkButton(
            top_card,
            text="▶ Iniciar Monitoreo",
            width=162,
            height=34,
            corner_radius=8,
            fg_color=CorporateTheme.PRIMARY,
            hover_color=CorporateTheme.PRIMARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._toggle_monitoring,
        )
        self.btn_toggle_stream.grid(row=0, column=3, padx=6, pady=12)

        self.btn_calibrate = ctk.CTkButton(
            top_card,
            text="🎯 Calibración en 1 Clic",
            width=172,
            height=34,
            corner_radius=8,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_calibrate_clicked,
        )
        self.btn_calibrate.grid(row=0, column=4, padx=6, pady=12)

        self.btn_reset_calib = ctk.CTkButton(
            top_card,
            text="↺ Base 0°",
            width=84,
            height=34,
            corner_radius=8,
            fg_color=CorporateTheme.CARD_ALT_BG,
            hover_color="#E2E8F0",
            text_color=CorporateTheme.TEXT_BODY,
            border_width=1,
            border_color=CorporateTheme.BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._on_reset_calibration_clicked,
        )
        self.btn_reset_calib.grid(row=0, column=5, padx=4, pady=12)

        self.btn_open_excel = ctk.CTkButton(
            top_card,
            text="📂 Abrir Excel",
            width=112,
            height=34,
            corner_radius=8,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_open_excel_clicked,
        )
        self.btn_open_excel.grid(row=0, column=6, padx=(4, 14), pady=12)

        # ---- Panel Central de Video Sagital ----
        self.video_card = ctk.CTkFrame(
            self.view_live,
            fg_color=CorporateTheme.CARD_BG,
            corner_radius=12,
            border_width=2,
            border_color=CorporateTheme.BORDER,
        )
        self.video_card.grid(row=1, column=0, sticky="nsew", padx=(0, 12))
        self.video_card.grid_rowconfigure(1, weight=1)
        self.video_card.grid_columnconfigure(0, weight=1)

        video_header = ctk.CTkFrame(self.video_card, fg_color="transparent")
        video_header.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        video_header.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            video_header,
            text="TELEMETRÍA EN VIVO — PLANO SAGITAL",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=CorporateTheme.TEXT_DARK,
        ).grid(row=0, column=0, sticky="w")

        self.lbl_live_banner = ctk.CTkLabel(
            video_header,
            text="Listo para iniciar monitoreo",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=CorporateTheme.TEXT_MUTED,
        )
        self.lbl_live_banner.grid(row=0, column=1, sticky="e")

        # tk.Canvas de alto rendimiento sin parpadeo para renderizado continuo de frames
        import tkinter as tk

        self.video_canvas = tk.Canvas(
            self.video_card,
            bg="#0F1C2E",
            highlightthickness=0,
            bd=0,
        )
        self.video_canvas.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.video_canvas.bind("<Configure>", self._on_video_canvas_resize)

        # ---- Panel HUD Lateral Derecho ----
        hud_scroll = ctk.CTkScrollableFrame(
            self.view_live,
            width=355,
            fg_color="transparent",
            corner_radius=0,
        )
        hud_scroll.grid(row=1, column=1, sticky="nsew")
        hud_scroll.grid_columnconfigure(0, weight=1)

        # 1) Tarjeta Estado de Red / FPS / Latencia
        conn_card = ctk.CTkFrame(
            hud_scroll,
            fg_color=CorporateTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=CorporateTheme.BORDER,
        )
        conn_card.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        conn_card.grid_columnconfigure((0, 1, 2), weight=1)

        conn_top = ctk.CTkFrame(conn_card, fg_color="transparent")
        conn_top.grid(row=0, column=0, columnspan=3, sticky="ew", padx=12, pady=(10, 6))
        conn_top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            conn_top,
            text="ESTADO DEL STREAM & RED",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=CorporateTheme.TEXT_MUTED,
        ).grid(row=0, column=0, sticky="w")

        self.badge_conn = ctk.CTkLabel(
            conn_top,
            text=" Detenido ",
            corner_radius=6,
            fg_color="#E2E8F0",
            text_color=CorporateTheme.TEXT_BODY,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
        )
        self.badge_conn.grid(row=0, column=1, sticky="e")

        self.lbl_hud_fps = self._create_mini_stat(conn_card, 1, 0, "Velocidad IA", "0.0 FPS")
        self.lbl_hud_latency = self._create_mini_stat(conn_card, 1, 1, "Latencia", "0 ms")
        self.lbl_hud_timer = self._create_mini_stat(conn_card, 1, 2, "Sesión", "00:00:00")

        self.lbl_hud_orientation = ctk.CTkLabel(
            conn_card,
            text="Orientación Sagital: Sin sujeto en escena",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=CorporateTheme.TEXT_MUTED,
            anchor="w",
        )
        self.lbl_hud_orientation.grid(
            row=2, column=0, columnspan=3, sticky="ew", padx=12, pady=(2, 10)
        )

        # 2) Tres Tarjetas de Telemetría Angular en Grados
        self._metric_widgets: Dict[str, Dict[str, Any]] = {}
        metric_specs = [
            (
                INCIDENCE_NECK,
                "1. Adelantamiento de Cuello (FHP)",
                "Ángulo craneovertebral Acromion → Trago",
            ),
            (
                INCIDENCE_SHOULDERS,
                "2. Hombros Adelantados (Protracción)",
                "Desviación escapular respecto a eje Cadera-Cervical",
            ),
            (
                INCIDENCE_BACK,
                "3. Espalda Curva (Cifosis / Slouching)",
                "Inclinación sagital Cadera → Hombro → Cervical",
            ),
        ]

        for row_idx, (inc_key, title, subtitle) in enumerate(metric_specs, start=1):
            card = ctk.CTkFrame(
                hud_scroll,
                fg_color=CorporateTheme.CARD_BG,
                corner_radius=12,
                border_width=1,
                border_color=CorporateTheme.BORDER,
            )
            card.grid(row=row_idx, column=0, sticky="ew", pady=(0, 10))
            card.grid_columnconfigure(0, weight=1)

            hdr = ctk.CTkFrame(card, fg_color="transparent")
            hdr.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 2))
            hdr.grid_columnconfigure(0, weight=1)

            ctk.CTkLabel(
                hdr,
                text=title,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=CorporateTheme.TEXT_DARK,
                anchor="w",
            ).grid(row=0, column=0, sticky="w")

            pill = ctk.CTkLabel(
                hdr,
                text=" Óptimo ",
                corner_radius=6,
                fg_color=CorporateTheme.OK_BG,
                text_color=CorporateTheme.OK_TEXT,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            )
            pill.grid(row=0, column=1, sticky="e")

            ctk.CTkLabel(
                card,
                text=subtitle,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=CorporateTheme.TEXT_MUTED,
                anchor="w",
            ).grid(row=1, column=0, sticky="ew", padx=12)

            val_row = ctk.CTkFrame(card, fg_color="transparent")
            val_row.grid(row=2, column=0, sticky="ew", padx=12, pady=(4, 4))
            val_row.grid_columnconfigure(1, weight=1)

            lbl_deg = ctk.CTkLabel(
                val_row,
                text="0.0°",
                font=ctk.CTkFont(family="Segoe UI", size=24, weight="bold"),
                text_color=CorporateTheme.PRIMARY,
            )
            lbl_deg.grid(row=0, column=0, sticky="w")

            lbl_meta = ctk.CTkLabel(
                val_row,
                text=f"Umbral: {self.posture_detector.get_thresholds()[inc_key]:.0f}° | Base: +0.0°",
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=CorporateTheme.TEXT_MUTED,
                anchor="e",
            )
            lbl_meta.grid(row=0, column=1, sticky="e")

            bar = ctk.CTkProgressBar(
                card,
                height=8,
                corner_radius=4,
                progress_color=CorporateTheme.OK_HEX,
                fg_color="#E2E8F0",
            )
            bar.grid(row=3, column=0, sticky="ew", padx=12, pady=(2, 10))
            bar.set(0.0)

            self._metric_widgets[inc_key] = {
                "card": card,
                "pill": pill,
                "deg": lbl_deg,
                "meta": lbl_meta,
                "bar": bar,
            }

        # 3) Tarjeta Configuración de Histéresis, Umbrales y Alertas
        cfg_card = ctk.CTkFrame(
            hud_scroll,
            fg_color=CorporateTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=CorporateTheme.BORDER,
        )
        cfg_card.grid(row=4, column=0, sticky="ew", pady=(0, 6))
        cfg_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            cfg_card,
            text="PARÁMETROS DE REACCIÓN Y ALERTAS",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=CorporateTheme.TEXT_MUTED,
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))

        self.lbl_debounce_val = ctk.CTkLabel(
            cfg_card,
            text="Ventana Histéresis / Debounce: 2.5 s",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=CorporateTheme.TEXT_DARK,
            anchor="w",
        )
        self.lbl_debounce_val.grid(row=1, column=0, sticky="ew", padx=12)

        self.slider_debounce = ctk.CTkSlider(
            cfg_card,
            from_=1.0,
            to=6.0,
            number_of_steps=10,
            button_color=CorporateTheme.PRIMARY,
            progress_color=CorporateTheme.PRIMARY,
            command=self._on_debounce_changed,
        )
        self.slider_debounce.set(2.5)
        self.slider_debounce.grid(row=2, column=0, sticky="ew", padx=12, pady=(4, 8))

        # Controles compactos de umbral por patología
        thresh_frame = ctk.CTkFrame(cfg_card, fg_color=CorporateTheme.CARD_ALT_BG, corner_radius=8)
        thresh_frame.grid(row=3, column=0, sticky="ew", padx=12, pady=(0, 8))
        thresh_frame.grid_columnconfigure((0, 1, 2), weight=1)

        self._thresh_entries: Dict[str, ctk.CTkEntry] = {}
        short_labels = [
            (INCIDENCE_NECK, "Cuello (°)", "20"),
            (INCIDENCE_SHOULDERS, "Hombros (°)", "14"),
            (INCIDENCE_BACK, "Espalda (°)", "15"),
        ]
        for c_idx, (inc_k, lbl_t, def_v) in enumerate(short_labels):
            ctk.CTkLabel(
                thresh_frame,
                text=lbl_t,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=CorporateTheme.TEXT_MUTED,
            ).grid(row=0, column=c_idx, padx=4, pady=(6, 2))
            ent = ctk.CTkEntry(
                thresh_frame,
                width=64,
                height=28,
                justify="center",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            )
            ent.insert(0, def_v)
            ent.grid(row=1, column=c_idx, padx=6, pady=(0, 8))
            ent.bind("<Return>", lambda _e, k=inc_k: self._apply_threshold_entry(k))
            ent.bind("<FocusOut>", lambda _e, k=inc_k: self._apply_threshold_entry(k))
            self._thresh_entries[inc_k] = ent

        switches_row = ctk.CTkFrame(cfg_card, fg_color="transparent")
        switches_row.grid(row=4, column=0, sticky="ew", padx=12, pady=(2, 12))
        switches_row.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkSwitch(
            switches_row,
            text="Alerta Sonora",
            variable=self._sound_alert_var,
            progress_color=CorporateTheme.PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkSwitch(
            switches_row,
            text="Alerta Visual",
            variable=self._visual_alert_var,
            progress_color=CorporateTheme.PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        ).grid(row=0, column=1, sticky="e")

    def _create_mini_stat(
        self, parent: ctk.CTkFrame, row: int, col: int, title: str, initial: str
    ) -> ctk.CTkLabel:
        box = ctk.CTkFrame(parent, fg_color=CorporateTheme.CARD_ALT_BG, corner_radius=8)
        box.grid(row=row, column=col, padx=6, pady=4, sticky="ew")
        ctk.CTkLabel(
            box,
            text=title,
            font=ctk.CTkFont(family="Segoe UI", size=10),
            text_color=CorporateTheme.TEXT_MUTED,
        ).pack(pady=(5, 0))
        val_lbl = ctk.CTkLabel(
            box,
            text=initial,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=CorporateTheme.TEXT_DARK,
        )
        val_lbl.pack(pady=(0, 5))
        return val_lbl



    # =========================================================================
    # ACCIONES Y EVENTOS DEL USUARIO
    # =========================================================================

    def _on_preset_selected(self, choice: str) -> None:
        template = self.SOURCE_PRESETS.get(choice, "0")
        self.entry_stream_url.delete(0, "end")
        self.entry_stream_url.insert(0, template)

    def _toggle_monitoring(self) -> None:
        if self.posture_detector.is_running:
            self.posture_detector.stop()
            self.btn_toggle_stream.configure(
                text="▶ Iniciar Monitoreo",
                fg_color=CorporateTheme.PRIMARY,
                hover_color=CorporateTheme.PRIMARY_HOVER,
            )
            self.badge_conn.configure(
                text=" Detenido ",
                fg_color="#E2E8F0",
                text_color=CorporateTheme.TEXT_BODY,
            )
            self.lbl_sidebar_state.configure(
                text="● Estado: En espera", text_color="#93C5FD"
            )
            self.video_card.configure(border_color=CorporateTheme.BORDER)
            stopped_img = PostureDetector._build_placeholder_frame(
                "Monitoreo Detenido",
                "Los registros posturales han sido guardados automáticamente en Excel",
            )
            self._last_rgb_frame = stopped_img
            self._render_frame_on_canvas(stopped_img)
        else:
            source_val = self.entry_stream_url.get().strip() or "0"
            self.btn_toggle_stream.configure(
                text="⏹ Detener Monitoreo",
                fg_color=CorporateTheme.CRIT_HEX,
                hover_color="#B91C1C",
            )
            self.lbl_sidebar_state.configure(
                text="● Estado: Monitoreando", text_color="#4ADE80"
            )
            self.posture_detector.start(source_val)

    def _on_calibrate_clicked(self) -> None:
        ok, msg = self.posture_detector.trigger_one_click_calibration()
        self.lbl_live_banner.configure(
            text=msg,
            text_color=CorporateTheme.PRIMARY if ok else CorporateTheme.WARN_TEXT,
        )
        if not ok:
            messagebox.showinfo("Calibración en 1 Clic", msg)

    def _on_reset_calibration_clicked(self) -> None:
        self.posture_detector.reset_calibration()
        self.lbl_live_banner.configure(
            text="Calibración restablecida a valores anatómicos estándar (0.0°)",
            text_color=CorporateTheme.TEXT_MUTED,
        )
        self._refresh_threshold_labels()

    def _on_debounce_changed(self, value: float) -> None:
        val_round = round(float(value), 1)
        self.lbl_debounce_val.configure(
            text=f"Ventana Histéresis / Debounce: {val_round:.1f} s"
        )
        self.posture_detector.set_debounce_seconds(val_round)

    def _apply_threshold_entry(self, incidence_key: str) -> None:
        ent = self._thresh_entries[incidence_key]
        raw_txt = ent.get().strip().replace(",", ".")
        try:
            val = float(raw_txt)
            val = max(5.0, min(50.0, val))
            self.posture_detector.set_threshold(incidence_key, val)
            ent.delete(0, "end")
            ent.insert(0, f"{val:.0f}")
            self._refresh_threshold_labels()
        except ValueError:
            cur = self.posture_detector.get_thresholds()[incidence_key]
            ent.delete(0, "end")
            ent.insert(0, f"{cur:.0f}")

    def _refresh_threshold_labels(self) -> None:
        thresholds = self.posture_detector.get_thresholds()
        offsets = self.posture_detector.get_baseline_offsets()
        for k, widgets in self._metric_widgets.items():
            widgets["meta"].configure(
                text=f"Umbral: {thresholds[k]:.0f}° | Base: {offsets[k]:+.1f}°"
            )

    def _on_open_excel_clicked(self) -> None:
        ok, msg = self.excel_manager.open_excel_external()
        if not ok:
            messagebox.showwarning("Abrir Archivo Excel", msg)

    # =========================================================================
    # BUCLE REACTIVO DE INTERFAZ Y RENDERIZADO DE TELEMETRÍA
    # =========================================================================

    def _schedule_ui_tick(self) -> None:
        if self._is_closing:
            return
        self._process_telemetry_queue()
        self._check_background_updates()
        self._ui_timer_id = self.after(33, self._schedule_ui_tick)

    def _process_telemetry_queue(self) -> None:
        latest_snap: Optional[TelemetrySnapshot] = None
        while True:
            try:
                latest_snap = self.telemetry_queue.get_nowait()
            except queue.Empty:
                break

        if latest_snap is None:
            return

        # Actualizar pie de barra lateral
        self.lbl_sidebar_device.configure(text=f"IA: {latest_snap.device_name}")

        # Actualizar frame en el lienzo de video
        if latest_snap.frame_rgb is not None:
            self._last_rgb_frame = latest_snap.frame_rgb
            self._render_frame_on_canvas(latest_snap.frame_rgb)

        # Estado de conexión / Watchdog
        if latest_snap.reconnecting:
            self.badge_conn.configure(
                text=f" {latest_snap.connection_label} ",
                fg_color=CorporateTheme.WARN_BG,
                text_color=CorporateTheme.WARN_TEXT,
            )
        elif latest_snap.connected:
            self.badge_conn.configure(
                text=f" {latest_snap.connection_label} ",
                fg_color=CorporateTheme.OK_BG,
                text_color=CorporateTheme.OK_TEXT,
            )
        else:
            self.badge_conn.configure(
                text=f" {latest_snap.connection_label} ",
                fg_color="#E2E8F0",
                text_color=CorporateTheme.TEXT_BODY,
            )

        eff_fps = (
            latest_snap.inference_fps
            if latest_snap.inference_fps > 0.0
            else latest_snap.stream_fps
        )
        self.lbl_hud_fps.configure(text=f"{eff_fps:.1f} FPS")
        self.lbl_hud_latency.configure(text=f"{latest_snap.latency_ms:.0f} ms")
        self.lbl_hud_timer.configure(
            text=_format_duration_hms(latest_snap.session_seconds)
        )

        if latest_snap.person_detected:
            self.lbl_hud_orientation.configure(
                text=f"Plano Sagital: {latest_snap.visible_side} • Mirando a {latest_snap.facing_direction}"
            )
        else:
            self.lbl_hud_orientation.configure(
                text="Plano Sagital: Esperando usuario de perfil..."
            )

        self.lbl_live_banner.configure(text=latest_snap.status_note)

        # Actualizar tarjetas de los 3 ángulos
        for inc_name, reading in latest_snap.metrics.items():
            w = self._metric_widgets.get(inc_name)
            if not w:
                continue

            w["deg"].configure(text=f"{reading.angle_deg:.1f}°")
            extra_sho = (
                f" | Desv: {reading.horizontal_shift_pct:.0f}%"
                if inc_name == INCIDENCE_SHOULDERS
                else ""
            )
            w["meta"].configure(
                text=(
                    f"Umbral: {reading.threshold_deg:.0f}° | "
                    f"Base: {reading.baseline_offset_deg:+.1f}°{extra_sho}"
                )
            )

            ratio = min(1.0, reading.angle_deg / max(1.0, reading.threshold_deg * 1.25))
            w["bar"].set(ratio)

            if reading.state == "INCIDENCIA":
                w["pill"].configure(
                    text=f" INCIDENCIA ({reading.active_duration_sec:.1f}s) ",
                    fg_color=CorporateTheme.CRIT_BG,
                    text_color=CorporateTheme.CRIT_TEXT,
                )
                w["deg"].configure(text_color=CorporateTheme.CRIT_HEX)
                w["bar"].configure(progress_color=CorporateTheme.CRIT_HEX)
                w["card"].configure(border_color=CorporateTheme.CRIT_HEX)
            elif reading.state == "PRE_ALERTA":
                deb_txt = (
                    f" ({reading.debounce_elapsed_sec:.1f}s)"
                    if reading.debounce_elapsed_sec > 0.05
                    else ""
                )
                w["pill"].configure(
                    text=f" Pre-Alerta{deb_txt} ",
                    fg_color=CorporateTheme.WARN_BG,
                    text_color=CorporateTheme.WARN_TEXT,
                )
                w["deg"].configure(text_color=CorporateTheme.WARN_HEX)
                w["bar"].configure(progress_color=CorporateTheme.WARN_HEX)
                w["card"].configure(border_color=CorporateTheme.WARN_HEX)
            else:
                w["pill"].configure(
                    text=" Óptimo ",
                    fg_color=CorporateTheme.OK_BG,
                    text_color=CorporateTheme.OK_TEXT,
                )
                w["deg"].configure(text_color=CorporateTheme.PRIMARY)
                w["bar"].configure(progress_color=CorporateTheme.OK_HEX)
                w["card"].configure(border_color=CorporateTheme.BORDER)

        # Borde visual de alerta y sonido opcional sin bloqueo
        if latest_snap.active_incidences and self._visual_alert_var.get():
            self.video_card.configure(border_color=CorporateTheme.CRIT_HEX)
        elif any(m.state == "PRE_ALERTA" for m in latest_snap.metrics.values()) and self._visual_alert_var.get():
            self.video_card.configure(border_color=CorporateTheme.WARN_HEX)
        else:
            self.video_card.configure(border_color=CorporateTheme.BORDER)

        if latest_snap.just_triggered_incidence and self._sound_alert_var.get():
            self._trigger_nonblocking_beep()

    def _check_background_updates(self) -> None:
        """Sincroniza el estado de persistencia de Excel en la barra lateral."""
        if self.excel_manager.has_pending_lock_warning:
            self.lbl_sidebar_excel.configure(
                text="Excel abierto (cola activa)", text_color="#FCD34D"
            )
        else:
            self.lbl_sidebar_excel.configure(
                text=f"Excel: {EXCEL_FILENAME}", text_color=CorporateTheme.SIDEBAR_MUTED
            )

    def _on_video_canvas_resize(self, _event: Any) -> None:
        if self._last_rgb_frame is not None:
            self._render_frame_on_canvas(self._last_rgb_frame)

    def _render_frame_on_canvas(self, frame_rgb: Optional[np.ndarray]) -> None:
        """Escala proporcionalmente la imagen manteniendo relación de aspecto exacta."""
        if self._is_closing or frame_rgb is None:
            return
        cw = self.video_canvas.winfo_width()
        ch = self.video_canvas.winfo_height()
        if cw < 40 or ch < 40:
            return

        fh, fw = frame_rgb.shape[:2]
        scale = min(cw / fw, ch / fh)
        new_w = max(1, int(fw * scale))
        new_h = max(1, int(fh * scale))

        pil_img = Image.fromarray(frame_rgb)
        if (new_w, new_h) != (fw, fh):
            pil_img = pil_img.resize((new_w, new_h), Image.Resampling.BILINEAR)

        photo = ImageTk.PhotoImage(image=pil_img)
        self._current_photo = photo
        self.video_canvas.delete("all")
        self.video_canvas.create_image(cw // 2, ch // 2, image=photo, anchor="center")

    def _trigger_nonblocking_beep(self) -> None:
        now = time.perf_counter()
        if (now - self._last_sound_alert_ts) < 4.0:
            return
        self._last_sound_alert_ts = now

        def _sound_worker() -> None:
            try:
                if HAS_WINSOUND:
                    winsound.Beep(880, 170)
                else:
                    print("\a", end="", flush=True)
            except Exception:
                pass

        threading.Thread(target=_sound_worker, daemon=True).start()

    # =========================================================================

    # =========================================================================
    # CIERRE ORDENADO Y SEGURO DE HILOS Y RECURSOS
    # =========================================================================

    def _on_close(self) -> None:
        if self._is_closing:
            return
        self._is_closing = True
        if self._ui_timer_id is not None:
            try:
                self.after_cancel(self._ui_timer_id)
            except Exception:
                pass

        try:
            self.posture_detector.stop()
        except Exception:
            pass

        try:
            self.excel_manager.shutdown(timeout=2.5)
        except Exception:
            pass

        try:
            self.quit()
            self.destroy()
        except Exception:
            pass


# =============================================================================
# PUNTO DE ENTRADA DE LA APLICACIÓN
# =============================================================================


def main() -> None:
    # Soporte HiDPI nítido en sistemas Windows
    if platform.system() == "Windows":
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    app = ErgonomicAppGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
