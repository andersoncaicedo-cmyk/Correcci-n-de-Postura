#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
ErgoSagital FisioCare Pro v2.0 — App Madre del Fisioterapeuta (Gestión Clínica)
===============================================================================
Mejoras implementadas en esta versión:
1. Gestión Clínica Longitudinal (Paciente vs. Sesión):
   - Agrupación automática de múltiples sesiones bajo un mismo Paciente (`ID_Paciente`
     y `Nombre_Persona`), permitiendo seguimiento de evolución a lo largo del tiempo.
   - Gráfica individual dual: desglose de la sesión activa + curva de evolución
     longitudinal del paciente a través de sus controles.
   - Escala Visual Analógica (EVA 0-10) del dolor antes y después de la sesión,
     junto con el perfil ergonómico/edad (ej. > 35 años, oficina > 6h).
2. Generación de Reportes Clínicos en PDF y Dosificador de Ejercicios Personalizados:
   - Exportación directa de Informe Clínico en PDF (`fpdf2` / `reportlab` / `matplotlib`
     fallback nativo sin dependencias extra) con datos del paciente, KPIs, gráficas
     de sesión, notas SOAP y rutina personalizada según la patología dominante.
   - Catálogo de 17 ejercicios de estiramiento y fortalecimiento (basado en Healthline
     Clinical Guidelines) clasificados por patología sagital (`Cuello Adelantado`,
     `Hombros Adelantados`, `Espalda Curva`), con dosificador interactivo (checkboxes,
     series, repeticiones/segundos) que se anexa al expediente y al PDF.
3. Triaje Visual, Buscador en Tiempo Real y Seguridad de Datos:
   - Semáforo de prioridad clínica en la lista de pacientes/sesiones según % de higiene
     postural e incidencias críticas.
   - Buscador instantáneo por nombre, ID de paciente, ID de sesión o fecha.
   - Fusión segura anti-colisión (Race Condition Protection) con `main.py` al guardar
     en `registro_higiene_postural.xlsx` y respaldos automáticos diarios en `/backups/`.
===============================================================================
"""

from __future__ import annotations

import datetime as dt
import io
import os
import shutil
import subprocess
import sys
import tempfile
import threading
from typing import Any, Dict, List, Optional, Tuple

# -----------------------------------------------------------------------------
# AUTO-BOOTSTRAP DE ENTORNO VIRTUAL (.venv) Y DLLs NATIVAS EN WINDOWS
# -----------------------------------------------------------------------------
if os.name == "nt":
    for _dll_Candidate in (
        sys.prefix,
        os.path.join(sys.prefix, "Scripts"),
        os.path.join(sys.prefix, "Library", "bin"),
    ):
        if os.path.isdir(_dll_Candidate):
            try:
                os.add_dll_directory(_dll_Candidate)
            except Exception:
                pass
            if _dll_Candidate not in os.environ.get("PATH", ""):
                os.environ["PATH"] = (
                    _dll_Candidate + os.pathsep + os.environ.get("PATH", "")
                )

try:
    import customtkinter as ctk
    import matplotlib
    import numpy as np
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    import pandas as pd
except ModuleNotFoundError as _missing_err:
    _venv_py = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        ".venv",
        "Scripts" if os.name == "nt" else "bin",
        "python.exe" if os.name == "nt" else "python",
    )
    if (
        os.path.exists(_venv_py)
        and os.environ.get("_ERGOSAGITAL_FISIO_VENV") != "1"
        and os.path.normcase(os.path.abspath(sys.executable))
        != os.path.normcase(os.path.abspath(_venv_py))
    ):
        _env = os.environ.copy()
        _env["_ERGOSAGITAL_FISIO_VENV"] = "1"
        raise SystemExit(subprocess.call([_venv_py, *sys.argv], env=_env))
    sys.stderr.write(
        f"\n[ErgoSagital Fisio] Dependencia faltante ({_missing_err}).\n"
        f"Ejecute con el entorno virtual .venv o use ejecutar_fisio.bat\n\n"
    )
    raise

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

matplotlib.use("TkAgg")
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure


# =============================================================================
# CONSTANTES Y ESQUEMA COMPARTIDO CON LA APP DE CAPTURA (`main.py`)
# =============================================================================

BASE_DIR: str = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILENAME: str = "registro_higiene_postural.xlsx"
EXCEL_FILEPATH: str = os.path.join(BASE_DIR, EXCEL_FILENAME)
BACKUP_DIR: str = os.path.join(BASE_DIR, "backups")
REPORTS_DIR: str = os.path.join(BASE_DIR, "reportes_pdf")
CAPTURE_APP_PATH: str = os.path.join(BASE_DIR, "main.py")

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
ALL_SEVERITIES: Tuple[str, str, str] = (
    SEVERITY_MILD,
    SEVERITY_MODERATE,
    SEVERITY_CRITICAL,
)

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
INCIDENCE_STORAGE_COLUMNS: List[str] = EXCEL_COLUMNS + ["ID_Sesion"]

# Esquema extendido compatible hacia atrás con Excel previo
SESSION_BASE_COLUMNS: List[str] = [
    "ID_Sesion",
    "Fecha",
    "Hora_Inicio",
    "Hora_Fin",
    "Duracion_Segundos",
    "Nombre_Persona",
    "Anotaciones",
]
SESSION_EXTENDED_COLUMNS: List[str] = SESSION_BASE_COLUMNS + [
    "ID_Paciente",
    "Perfil_Riesgo",
    "EVA_Pre",
    "EVA_Post",
    "Rutina_Prescrita",
]

RISK_PROFILES: Tuple[str, ...] = (
    "Estándar (Prevención General)",
    "Adulto > 35 años (Prevención Lumbar)",
    "Oficina / Pantalla > 6h/día",
    "Rehabilitación Supervisada (Post-Dolor)",
)


class ClinicalTheme:
    """Paleta clínica azul corporativo oscuro, cian médico y superficies claras."""

    SIDEBAR_BG = "#0B253C"
    SIDEBAR_CARD = "#133452"
    SIDEBAR_HOVER = "#1C456B"
    SIDEBAR_ACTIVE = "#0284C7"
    SIDEBAR_TEXT = "#F8FAFC"
    SIDEBAR_MUTED = "#94A3B8"

    APP_BG = "#F1F5F9"
    CARD_BG = "#FFFFFF"
    CARD_ALT_BG = "#F8FAFC"
    BORDER = "#CBD5E1"

    PRIMARY = "#0284C7"
    PRIMARY_HOVER = "#0369A1"
    SECONDARY = "#2563EB"
    SECONDARY_HOVER = "#1D4ED8"
    TEAL = "#0D9488"
    TEAL_HOVER = "#0F766E"
    INDIGO = "#4F46E5"
    INDIGO_HOVER = "#4338CA"

    TEXT_PRIMARY = "#0F172A"
    TEXT_SECONDARY = "#334155"
    TEXT_MUTED = "#64748B"

    SUCCESS = "#16A34A"
    SUCCESS_BG = "#DCFCE7"
    WARNING = "#D97706"
    WARNING_BG = "#FEF3C7"
    DANGER = "#DC2626"
    DANGER_BG = "#FEE2E2"

    CHART_COLORS = {
        INCIDENCE_NECK: "#2563EB",
        INCIDENCE_BACK: "#0891B2",
        INCIDENCE_SHOULDERS: "#6366F1",
    }
    SEVERITY_COLORS = {
        SEVERITY_MILD: "#EAB308",
        SEVERITY_MODERATE: "#F97316",
        SEVERITY_CRITICAL: "#EF4444",
    }


# =============================================================================
# CATÁLOGO CLÍNICO DE EJERCICIOS POR PATOLOGÍA (BASADO EN GUÍA HEALTHLINE)
# =============================================================================
# Incluye los 17 movimientos de estiramiento y fortalecimiento cervical,
# escapular, dorsal y lumbar organizados por patología detectada.

EXERCISE_CATALOG: Dict[str, List[Dict[str, str]]] = {
    INCIDENCE_NECK: [
        {
            "id": "NECK-01",
            "tipo": "Estiramiento",
            "nombre": "Flexión y Rotación Lateral del Cuello",
            "zona": "Cuello y Trapecio Superior",
            "dosificacion": "2-3 series x 10 s por lado (30-60 s total)",
            "instrucciones": (
                "Sentado o de pie con vista al frente, inclinar la oreja hacia el hombro derecho "
                "durante 10 s para estirar el trapecio. Girar lentamente la cabeza hacia el hombro "
                "opuesto haciendo pausa de 10 s y regresar al centro. Repetir hacia el lado izquierdo."
            ),
        },
        {
            "id": "NECK-02",
            "tipo": "Fortalecimiento",
            "nombre": "Ángulos en Pared (Wall Angels / Ángel de Nieve)",
            "zona": "Cuello, Hombros y Espalda Alta",
            "dosificacion": "3 series x 10 repeticiones",
            "instrucciones": (
                "Espalda y occipucio apoyados contra la pared. Brazos en forma de 'T' con codos a 90°. "
                "Deslizar lentamente los brazos hacia arriba hasta que los dedos se toquen sobre la "
                "cabeza manteniendo antebrazos y dorso pegados a la pared, y descender controlado."
            ),
        },
        {
            "id": "NECK-03",
            "tipo": "Estiramiento",
            "nombre": "Movimientos de Brazos por Encima de la Cabeza",
            "zona": "Cuello Lateral, Hombros y Dorsal",
            "dosificacion": "5 repeticiones por brazo (sostener 5 s)",
            "instrucciones": (
                "Sentado con pies firmes en el suelo, extender el brazo derecho por encima de la cabeza "
                "inclinando suavemente el torso hacia la izquierda hasta sentir apertura lateral. "
                "Regresar al centro y alternar con el brazo izquierdo."
            ),
        },
        {
            "id": "NECK-04",
            "tipo": "Fortalecimiento",
            "nombre": "Activación Cervical Profunda (Chin Tuck / Retracción)",
            "zona": "Flexores Cervicales Profundos (Largo del Cuello)",
            "dosificacion": "3 series x 12 rep (isometría de 6 s)",
            "instrucciones": (
                "Con la mirada horizontal, deslizar el mentón directamente hacia atrás (doble mentón) "
                "sin inclinar la cabeza arriba o abajo, alineando el trago de la oreja con el acromion."
            ),
        },
    ],
    INCIDENCE_SHOULDERS: [
        {
            "id": "SHO-01",
            "tipo": "Estiramiento",
            "nombre": "Estiramiento de Pecho en Marco de Puerta",
            "zona": "Pectoral Mayor/Menor y Hombros Anteriores",
            "dosificacion": "3 series x 10-15 segundos",
            "instrucciones": (
                "De pie frente al marco de una puerta, apoyar ambos antebrazos con codos flexionados "
                "a 90°. Adelantar suavemente el peso del tronco hasta sentir estiramiento en pecho y "
                "cara anterior de hombros sin arquear la zona lumbar."
            ),
        },
        {
            "id": "SHO-02",
            "tipo": "Estiramiento",
            "nombre": "Rotación de Hombros (Círculos Escapulares)",
            "zona": "Hombros y Cintura Escapular",
            "dosificacion": "2-3 series x 5 rotaciones atrás + 5 adelante",
            "instrucciones": (
                "De pie con brazos relajados a los costados, realizar círculos amplios elevando "
                "hombros y llevándolos hacia atrás y abajo (5 veces), luego 5 veces hacia adelante."
            ),
        },
        {
            "id": "SHO-03",
            "tipo": "Estiramiento",
            "nombre": "Estiramiento Mariposa Escapular",
            "zona": "Romboides y Deltoides Posterior",
            "dosificacion": "3-5 repeticiones x 5-10 segundos",
            "instrucciones": (
                "Colocar las palmas de las manos sobre los hombros opuestos (abrazándose) y juntar "
                "los codos al frente suavemente hasta sentir apertura entre los omóplatos."
            ),
        },
        {
            "id": "SHO-04",
            "tipo": "Fortalecimiento",
            "nombre": "Face Pull con Banda Elástica",
            "zona": "Trapecio Medio/Inferior y Manguito Rotador",
            "dosificacion": "3 series x 12 repeticiones",
            "instrucciones": (
                "Fijar banda elástica por encima del nivel de los ojos. Tirar de las agarraderas "
                "directamente hacia el rostro abriendo los codos hacia los lados y juntando escápulas."
            ),
        },
        {
            "id": "SHO-05",
            "tipo": "Fortalecimiento",
            "nombre": "Retracción Escapular Isométrica",
            "zona": "Estabilizadores Escapulares",
            "dosificacion": "3-5 repeticiones x 10 segundos",
            "instrucciones": (
                "Con brazos a los costados y pulgares apuntando hacia afuera, apretar ambos omóplatos "
                "hacia la columna y hacia abajo sin encoger los hombros hacia las orejas."
            ),
        },
        {
            "id": "SHO-06",
            "tipo": "Fortalecimiento",
            "nombre": "Mosca Invertida Inclinada (Reverse Fly)",
            "zona": "Deltoides Posterior y Espalda Alta",
            "dosificacion": "3 series x 12 repeticiones (mancuernas ligeras)",
            "instrucciones": (
                "De pie con rodillas semiflexionadas y torso inclinado a 45° con espalda neutra, "
                "elevar los brazos lateralmente hasta la altura de los hombros apretando escápulas."
            ),
        },
    ],
    INCIDENCE_BACK: [
        {
            "id": "BACK-01",
            "tipo": "Estiramiento",
            "nombre": "Estiramiento Gato-Vaca (Cat-Cow)",
            "zona": "Columna Torácica y Lumbar",
            "dosificacion": "5 ciclos lentos (3-5 s por fase)",
            "instrucciones": (
                "En cuadrupedia (manos bajo hombros, rodillas bajo caderas), inhalar redondeando la "
                "espalda hacia el techo y metiendo pelvis (3-5 s); exhalar dejando caer el abdomen "
                "suavemente y elevando la mirada (3-5 s)."
            ),
        },
        {
            "id": "BACK-02",
            "tipo": "Estiramiento",
            "nombre": "Extensión del Tórax en Silla o Rodillo (Foam Roller)",
            "zona": "Espalda Alta y Media (T4-T10)",
            "dosificacion": "3 repeticiones x 10 segundos",
            "instrucciones": (
                "Sentado en silla con respaldo medio (o sobre rodillo dorsal), extender los brazos "
                "por encima de la cabeza y dejar caer suavemente el tronco superior hacia atrás "
                "abriendo la caja torácica."
            ),
        },
        {
            "id": "BACK-03",
            "tipo": "Estiramiento",
            "nombre": "Posición del Niño (Child's Pose)",
            "zona": "Espalda Alta, Media, Baja y Hombros",
            "dosificacion": "3 series x 15-30 segundos",
            "instrucciones": (
                "Desde cuadrupedia, juntar dedos gordos de los pies, separar rodillas y llevar "
                "glúteos hacia talones extendiendo brazos al frente hasta apoyar la frente en el suelo."
            ),
        },
        {
            "id": "BACK-04",
            "tipo": "Estiramiento",
            "nombre": "Rodilla al Pecho en Decúbito Supino",
            "zona": "Espalda Baja y Musculatura Glútea",
            "dosificacion": "3 series x 10 segundos por pierna",
            "instrucciones": (
                "Acostado boca arriba, llevar una rodilla hacia el pecho sujetándola con ambas manos "
                "mientras la otra pierna permanece apoyada; sostener 10 s y alternar."
            ),
        },
        {
            "id": "BACK-05",
            "tipo": "Estiramiento",
            "nombre": "Rotación Torácica en Silla",
            "zona": "Espalda Alta, Media y Baja",
            "dosificacion": "3 repeticiones x 10 segundos por lado",
            "instrucciones": (
                "Sentado de lado en una silla con el costado derecho junto al respaldo, girar el "
                "tronco sujetando el respaldo sin mover caderas ni piernas. Sostener 10 s y cambiar de lado."
            ),
        },
        {
            "id": "BACK-06",
            "tipo": "Fortalecimiento",
            "nombre": "Remo con Banda o Mancuerna (Fila / Row)",
            "zona": "Dorsal Ancho, Romboides y Trapecio Medio",
            "dosificacion": "3 series x 12 repeticiones",
            "instrucciones": (
                "Con espalda recta, tirar de la banda elástica o mancuerna llevando los codos pegados "
                "al tronco hacia atrás y activando la musculatura dorsal sin encorvar el cuello."
            ),
        },
        {
            "id": "BACK-07",
            "tipo": "Fortalecimiento",
            "nombre": "Halón para el Dorsal (Lat Pulldown con Banda)",
            "zona": "Dorsales y Estabilizadores del Tronco",
            "dosificacion": "3 series x 12 repeticiones",
            "instrucciones": (
                "De rodillas o sentado bajo una banda anclada en alto, traccionar hacia abajo hasta "
                "que los brazos queden paralelos al suelo haciendo pausa de 2 s abajo."
            ),
        },
        {
            "id": "BACK-08",
            "tipo": "Fortalecimiento",
            "nombre": "Superman Controlado (Extensión Lumbar/Dorsal)",
            "zona": "Erectores Espinales, Espalda Media/Baja y Glúteos",
            "dosificacion": "3 series x 10 repeticiones (pausa 3 s)",
            "instrucciones": (
                "Boca abajo con cuello neutro mirando al suelo y brazos extendidos al frente, elevar "
                "simultáneamente brazos y piernas unos centímetros activando glúteos y paravertebrales."
            ),
        },
    ],
}


# =============================================================================
# BASE DE CONOCIMIENTO CLÍNICO Y BIOMECÁNICO DEL FISIOTERAPEUTA
# =============================================================================

CLINICAL_KNOWLEDGE_BASE: Dict[str, Dict[str, Any]] = {
    INCIDENCE_NECK: {
        "codigo_clinico": "FHP-SAG-01 | Forward Head Posture (Protracción Craneocervical)",
        "color": "#2563EB",
        "pivotes_sagitales": (
            "Pivote proximal: Acromion (articulación acromioclavicular / C7). "
            "Pivote distal: Conducto auditivo externo (Trago de la oreja). "
            "Vector de referencia: Línea de plomada vertical sagital ascendente desde el acromion."
        ),
        "definicion_biomecanica": (
            "El Adelantamiento de Cuello (FHP) consiste en la traslación anterior de la cabeza "
            "respecto al eje gravitacional de los hombros en el plano sagital. Produce una "
            "hiperflexión del segmento cervical inferior (C4-C7) combinada con una hiperextensión "
            "compensatoria del segmento suboccipital (C0-C2) para mantener la mirada horizontal."
        ),
        "carga_raquidea_hansraj": (
            "Modelo Biomecánico de Hansraj (Carga Efectiva sobre Disco C7-T1):\n"
            "• 0° (Postura Neutra): 4.5 – 5.5 kg (peso anatómico cefálico basal)\n"
            "• 15° de inclinación anterior (Umbral Leve): ~12.2 kg de compresión cervical\n"
            "• 30° de inclinación anterior (Moderada): ~18.1 kg de compresión cervical\n"
            "• 45° de inclinación anterior (Crítica): ~22.2 kg de compresión cervical\n"
            "• 60° de inclinación anterior: ~27.2 kg (riesgo alto de hernia discal C5-C6 / C6-C7)"
        ),
        "musculos_acortados": (
            "• Suboccipitales (rectos y oblicuos posteriores de la cabeza)\n"
            "• Esternocleidomastoideo (ECOM) bilateral y Escalenos (anterior y medio)\n"
            "• Trapecio fibras superiores y Elevador de la escápula\n"
            "• Pectoral menor (cadena sinérgica anterior)"
        ),
        "musculos_inhibidos": (
            "• Flexores cervicales profundos (Largo del cuello y Largo de la cabeza)\n"
            "• Recto anterior y lateral de la cabeza\n"
            "• Romboides y Trapecio fibras medias/inferiores (estabilizadores dorsales)"
        ),
        "umbrales_sistema": (
            "• Óptimo: < 15.0° respecto a su calibración basal\n"
            "• Incidencia Leve: 15.0° a 18.7° (+0% a +25% sobre umbral)\n"
            "• Incidencia Moderada: 18.8° a 23.2° (+25% a +55% sobre umbral)\n"
            "• Incidencia Crítica: > 23.2° (o exposición sostenida > 18 s)"
        ),
        "protocolo_fisioterapeutico": (
            "PLAN FISIOTERAPÉUTICO RECOMENDADO (CUELLO ADELANTADO / FHP):\n"
            "1. Estiramiento: Flexión y rotación lateral del cuello (2-3 series x 10 s/lado) + "
            "Movimientos de brazos por encima de la cabeza (5 rep/brazo).\n"
            "2. Fortalecimiento: Ángulos en pared / Wall Angels (3x10 rep) + Chin Tuck isométrico "
            "(3x12 rep x 6 s).\n"
            "3. Ergonomía Visual: Elevar el borde superior del monitor a la altura horizontal de "
            "los ojos (55-70 cm de distancia) para evitar proyección cefálica."
        ),
    },
    INCIDENCE_SHOULDERS: {
        "codigo_clinico": "PRO-ESC-02 | Protracción Escapular y Rotación Interna Glenohumeral",
        "color": "#6366F1",
        "pivotes_sagitales": (
            "Pivote evaluado: Centro articular del Hombro (Acromion). "
            "Eje de referencia: Línea media troncal interpolada entre el Trocánter Mayor (Cadera) "
            "y la Base Cervical. Se mide la desviación angular y traslación anterior porcentual."
        ),
        "definicion_biomecanica": (
            "Los Hombros Adelantados corresponden a la abducción y traslación anterior de la "
            "escápula sobre la parrilla costal (protracción escapular), acompañada de inclinación "
            "anterior del acromion y rotación interna del húmero. Reduce el espacio subacromial y "
            "predispone a pinzamiento del manguito rotador y síndrome cruzado superior de Janda."
        ),
        "carga_raquidea_hansraj": (
            "Impacto Articular y Neurovascular:\n"
            "• Disminución de 28% a 42% del espacio subacromial durante la flexión de hombro.\n"
            "• Compresión del plexo braquial y vasos subclavios en el desfiladero torácico "
            "(riesgo de parestesias en miembro superior al usar teclado/ratón).\n"
            "• Sobrecarga excéntrica crónica en la unión cervicodorsal (C7-T3)."
        ),
        "musculos_acortados": (
            "• Pectoral menor (principal motor de la basculación anterior coracoidea)\n"
            "• Pectoral mayor (porción clavicular y esternocostal)\n"
            "• Serrato anterior superior y Subclavio\n"
            "• Subescapular y Redondo mayor (rotadores internos)"
        ),
        "musculos_inhibidos": (
            "• Trapecio fibras medias e inferiores (retractores y depresores escapulares)\n"
            "• Romboides mayor y menor\n"
            "• Infraespinoso y Redondo menor (rotadores externos del manguito rotador)"
        ),
        "umbrales_sistema": (
            "• Óptimo: < 14.0° de desviación sagital anterior\n"
            "• Incidencia Leve: 14.0° a 17.5° (+0% a +25% sobre umbral)\n"
            "• Incidencia Moderada: 17.6° a 21.7° (+25% a +55% sobre umbral)\n"
            "• Incidencia Crítica: > 21.7° (o protracción sostenida > 18 s)"
        ),
        "protocolo_fisioterapeutico": (
            "PLAN FISIOTERAPÉUTICO RECOMENDADO (HOMBROS ADELANTADOS / PROTRACCIÓN):\n"
            "1. Estiramiento: Estiramiento de pecho en marco de puerta a 90° (3x15 s) + "
            "Rotación de hombros (5 atrás / 5 adelante) + Mariposa escapular (3x10 s).\n"
            "2. Fortalecimiento: Face Pull con banda elástica (3x12 rep) + Retracción escapular "
            "isométrica (5x10 s) + Mosca invertida inclinada (3x12 rep).\n"
            "3. Ajuste de Periféricos: Apoyar antebrazos a 90° cerca del tronco; acercar teclado "
            "y ratón a menos de 15 cm del borde de la mesa."
        ),
    },
    INCIDENCE_BACK: {
        "codigo_clinico": "CIF-TOR-03 | Cifosis Torácica Funcional / Slouching (Espalda Curva)",
        "color": "#0891B2",
        "pivotes_sagitales": (
            "Pivote inferior: Trocánter mayor (Cadera). Pivote medio: Acromion (Hombro). "
            "Pivote superior: Proyección cervical. Combina el ángulo de inclinación anterior "
            "del tronco y el arco de flexión cifótica dorsal (incluso en sedestación deslizada en C)."
        ),
        "definicion_biomecanica": (
            "La Espalda Curva (Slouching) implica un incremento de la convexidad posterior "
            "del raquis torácico (T1-T12) junto con retroversión pélvica e inversión de la "
            "lordosis lumbar fisiológica en sedestación. Desplaza el núcleo pulposo hacia el "
            "anillo fibroso posterior en los segmentos lumbares L4-L5 y L5-S1."
        ),
        "carga_raquidea_hansraj": (
            "Modelo de Presión Intradiscal de Nachemson (Disco L3-L4 en Sedestación):\n"
            "• Bipedestación erguida neutra: 100% de carga base de referencia\n"
            "• Sedestación erguida con soporte lumbar: ~140% de presión intradiscal\n"
            "• Sedestación encorvada (Espalda Curva > 14°): ~185% a 210% de presión intradiscal\n"
            "• Sedestación encorvada con inclinación anterior (> 22°): hasta 275% de carga discal"
        ),
        "musculos_acortados": (
            "• Recto abdominal y Oblicuos externos (en patrón de colapso anterior)\n"
            "• Isquiotibiales proximales (inducen retroversión pélvica en silla)\n"
            "• Ligamento longitudinal anterior y musculatura intercostal anterior"
        ),
        "musculos_inhibidos": (
            "• Erectores espinales torácicos (Iliocostal, Longísimo y Espinoso torácico)\n"
            "• Multífidos lumbares y Cuadrado lumbar estabilizador\n"
            "• Psoas ilíaco (porción estabilizadora de la lordosis lumbar neutra)"
        ),
        "umbrales_sistema": (
            "• Óptimo: < 14.0° de flexión/inclinación cifótica\n"
            "• Incidencia Leve: 14.0° a 17.5° (+0% a +25% sobre umbral)\n"
            "• Incidencia Moderada: 17.6° a 21.7° (+25% a +55% sobre umbral)\n"
            "• Incidencia Crítica: > 21.7° (o colapso dorsal sostenido > 18 s)"
        ),
        "protocolo_fisioterapeutico": (
            "PLAN FISIOTERAPÉUTICO RECOMENDADO (ESPALDA CURVA / CIFOSIS FUNCIONAL):\n"
            "1. Estiramiento y Movilidad: Gato-Vaca / Cat-Cow (5 ciclos) + Extensión del tórax "
            "en silla/rodillo (3x10 s) + Posición del niño (3x15 s) + Rodilla al pecho (3x10 s/lado).\n"
            "2. Fortalecimiento: Remo con banda/mancuerna (3x12 rep) + Halón dorsal (3x12 rep) + "
            "Superman controlado (3x10 rep x 3 s).\n"
            "3. Higiene de Sedestación: Apoyar sacro al fondo del asiento con rodillo lumbar "
            "en L3-L4 y realizar pausas activas de 2 min cada 45 min."
        ),
    },
}


# =============================================================================
# UTILIDADES DE FORMATO Y CÁLCULO TEMPORAL
# =============================================================================

def format_seconds_human(seconds: float) -> str:
    """Convierte segundos a formato legible clínico (ej. '3m 26s' o '41.6s')."""
    sec = max(0.0, float(seconds))
    if sec < 60.0:
        return f"{sec:.1f} s"
    minutes = int(sec // 60)
    rem_sec = int(round(sec % 60))
    if minutes < 60:
        return f"{minutes}m {rem_sec:02d}s"
    hours = minutes // 60
    rem_min = minutes % 60
    return f"{hours}h {rem_min:02d}m"


def parse_hms_to_seconds(hms_str: str) -> Optional[int]:
    """Convierte 'HH:MM:SS' en segundos desde medianoche."""
    clean = str(hms_str or "").strip()[:8]
    parts = clean.split(":")
    if len(parts) < 2:
        return None
    try:
        h = int(parts[0])
        m = int(parts[1])
        s = int(float(parts[2])) if len(parts) >= 3 else 0
        return h * 3600 + m * 60 + s
    except Exception:
        return None


# =============================================================================
# GENERADOR DE INFORME CLÍNICO EN PDF (NATIVO MULTIPÁGINA CON MATPLOTLIB)
# =============================================================================

class ClinicalPDFReportGenerator:
    """
    Genera un informe clínico profesional en formato PDF de 2 páginas usando
    Matplotlib PdfPages (sin depender de librerías externas adicionales).
    Página 1: Encabezado clínico, datos del paciente, KPIs biomecánicos, escala EVA
              del dolor, gráfica de barras + cronología de ángulos y notas SOAP.
    Página 2: Plan de Rehabilitación y Ejercicios Terapéuticos Personalizados según
              la patología dominante del paciente (con instrucciones paso a paso).
    """

    @staticmethod
    def generate_patient_pdf(
        output_path: str,
        profile: Dict[str, Any],
        longitudinal_sessions: List[Dict[str, Any]],
        selected_exercises: List[Dict[str, str]],
    ) -> Tuple[bool, str]:
        try:
            os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
            with PdfPages(output_path) as pdf:
                # -------------------------------------------------------------
                # PÁGINA 1: REPORTE CLÍNICO, BIOMECÁNICA Y NOTAS SOAP
                # -------------------------------------------------------------
                fig1 = Figure(figsize=(8.27, 11.69), dpi=150, facecolor="#FFFFFF")
                ax_bg = fig1.add_axes([0, 0, 1, 1])
                ax_bg.set_axis_off()

                # Banner superior corporativo
                ax_bg.add_patch(
                    matplotlib.patches.Rectangle(
                        (0.0, 0.915), 1.0, 0.085, facecolor="#0B253C", transform=ax_bg.transAxes
                    )
                )
                ax_bg.text(
                    0.05,
                    0.962,
                    "ERGOSAGITAL FISIOCARE PRO — INFORME CLÍNICO POSTURAL",
                    color="#FFFFFF",
                    fontsize=13,
                    fontweight="bold",
                    transform=ax_bg.transAxes,
                )
                ax_bg.text(
                    0.05,
                    0.935,
                    "Evaluación Biomecánica Sagital por Visión Artificial | Universidad del Cauca — Bioingeniería",
                    color="#93C5FD",
                    fontsize=8,
                    transform=ax_bg.transAxes,
                )

                # Ficha de Identificación del Paciente
                ax_bg.add_patch(
                    matplotlib.patches.FancyBboxPatch(
                        (0.05, 0.795),
                        0.90,
                        0.105,
                        boxstyle="round,pad=0.008",
                        facecolor="#F8FAFC",
                        edgecolor="#CBD5E1",
                        linewidth=1.0,
                        transform=ax_bg.transAxes,
                    )
                )
                p_name = profile.get("person_name", "Paciente")
                p_id = profile.get("patient_id", "PAC-001")
                s_id = profile.get("session_id", "SES-0001")
                fecha = profile.get("fecha", "")
                horario = f"{profile.get('hora_inicio', '')} - {profile.get('hora_fin', '')}"
                risk_prof = profile.get("risk_profile", RISK_PROFILES[0])
                eva_pre = profile.get("eva_pre", 0)
                eva_post = profile.get("eva_post", 0)

                ax_bg.text(
                    0.065,
                    0.878,
                    f"PACIENTE: {p_name}   ({p_id})",
                    fontsize=10,
                    fontweight="bold",
                    color="#0F172A",
                    transform=ax_bg.transAxes,
                )
                ax_bg.text(
                    0.065,
                    0.852,
                    f"Sesión Evaluada: {s_id}  |  Fecha: {fecha}  |  Horario: {horario}",
                    fontsize=8,
                    color="#334155",
                    transform=ax_bg.transAxes,
                )
                ax_bg.text(
                    0.065,
                    0.828,
                    f"Perfil Clínico: {risk_prof}  |  Controles acumulados del paciente: {len(longitudinal_sessions)}",
                    fontsize=8,
                    color="#334155",
                    transform=ax_bg.transAxes,
                )
                ax_bg.text(
                    0.065,
                    0.805,
                    f"Escala Visual Analógica del Dolor (EVA 0-10):   Pre-Sesión: {eva_pre}/10   →   Post-Sesión: {eva_post}/10",
                    fontsize=8,
                    fontweight="bold",
                    color="#0369A1",
                    transform=ax_bg.transAxes,
                )

                # Tarjetas KPI Biomecánicas (4 columnas)
                kpis = [
                    (
                        "TIEMPO MONITOREADO",
                        format_seconds_human(profile.get("effective_monitored_sec", 0.0)),
                        f"Mala postura: {format_seconds_human(profile.get('bad_posture_sec', 0.0))}",
                        "#0284C7",
                    ),
                    (
                        "HIGIENE POSTURAL",
                        f"{profile.get('hygiene_score_pct', 100.0):.1f}%",
                        f"Total eventos: {profile.get('event_count', 0)}",
                        "#16A34A" if profile.get("hygiene_score_pct", 100.0) >= 75 else "#DC2626",
                    ),
                    (
                        "PATOLOGÍA DOMINANTE",
                        str(profile.get("dominant_pathology", "Postura Óptima")),
                        "Mayor impacto sagital",
                        "#1E293B",
                    ),
                    (
                        "ÁNGULO MEDIO / PICO",
                        f"{profile.get('mean_angle_deg', 0.0):.1f}° / {profile.get('max_angle_deg', 0.0):.1f}°",
                        f"Críticas: {profile.get('severities', {}).get(SEVERITY_CRITICAL, 0)}",
                        "#D97706",
                    ),
                ]
                for idx, (k_tit, k_val, k_sub, k_col) in enumerate(kpis):
                    x0 = 0.05 + idx * 0.228
                    ax_bg.add_patch(
                        matplotlib.patches.FancyBboxPatch(
                            (x0, 0.70),
                            0.214,
                            0.08,
                            boxstyle="round,pad=0.005",
                            facecolor="#FFFFFF",
                            edgecolor=k_col,
                            linewidth=1.1,
                            transform=ax_bg.transAxes,
                        )
                    )
                    ax_bg.text(
                        x0 + 0.01,
                        0.762,
                        k_tit,
                        fontsize=7,
                        fontweight="bold",
                        color="#64748B",
                        transform=ax_bg.transAxes,
                    )
                    ax_bg.text(
                        x0 + 0.01,
                        0.733,
                        k_val[:22],
                        fontsize=9,
                        fontweight="bold",
                        color=k_col,
                        transform=ax_bg.transAxes,
                    )
                    ax_bg.text(
                        x0 + 0.01,
                        0.710,
                        k_sub,
                        fontsize=7,
                        color="#475569",
                        transform=ax_bg.transAxes,
                    )

                # Gráficas Biomecánicas Embebidas en Página 1
                ax_bar = fig1.add_axes([0.08, 0.44, 0.38, 0.21])
                ax_evo = fig1.add_axes([0.55, 0.44, 0.39, 0.21])

                short_lbls = ["Cuello\nAdelantado", "Espalda\nCurva", "Hombros\nAdelantados"]
                counts = [profile["by_type"][k]["count"] for k in ALL_INCIDENCES]
                durs = [profile["by_type"][k]["duration_sec"] for k in ALL_INCIDENCES]
                cols = [ClinicalTheme.CHART_COLORS[k] for k in ALL_INCIDENCES]

                bars = ax_bar.bar(np.arange(3), counts, color=cols, width=0.5)
                ax_bar.set_xticks(np.arange(3))
                ax_bar.set_xticklabels(short_lbls, fontsize=7)
                ax_bar.set_ylabel("N° Eventos", fontsize=7)
                ax_bar.set_title("Incidencias de la Sesión", fontsize=8, fontweight="bold")
                ax_bar.set_ylim(0, max(max(counts) * 1.35, 3))
                ax_bar.grid(axis="y", linestyle="--", alpha=0.35)
                for b, c_v, d_v in zip(bars, counts, durs):
                    ax_bar.text(
                        b.get_x() + b.get_width() / 2.0,
                        b.get_height() + 0.1,
                        f"{c_v} ({d_v:.0f}s)",
                        ha="center",
                        fontsize=7,
                        fontweight="bold",
                    )

                # Gráfica derecha: Evolución longitudinal si tiene >1 sesión, sino cronología de ángulos
                if len(longitudinal_sessions) > 1:
                    s_labels = [s["fecha"][5:] for s in longitudinal_sessions]
                    h_scores = [s["hygiene_score_pct"] for s in longitudinal_sessions]
                    m_angles = [s["mean_angle_deg"] for s in longitudinal_sessions]
                    x_s = np.arange(len(s_labels))
                    ax_evo.plot(
                        x_s, h_scores, marker="o", color="#16A34A", linewidth=2, label="% Higiene"
                    )
                    ax_evo.plot(
                        x_s, m_angles, marker="s", color="#2563EB", linewidth=1.8, label="Ángulo Medio (°)"
                    )
                    ax_evo.set_xticks(x_s)
                    ax_evo.set_xticklabels(s_labels, fontsize=7)
                    ax_evo.set_title("Evolución Longitudinal del Paciente", fontsize=8, fontweight="bold")
                    ax_evo.grid(True, linestyle="--", alpha=0.35)
                    ax_evo.legend(fontsize=6)
                else:
                    ev_df = profile.get("events_df", pd.DataFrame())
                    if not ev_df.empty:
                        for inc_n in ALL_INCIDENCES:
                            sub = ev_df[ev_df["Tipo_Incidencia"] == inc_n]
                            if not sub.empty:
                                ax_evo.plot(
                                    sub["Hora"].astype(str),
                                    sub["Angulo_Detectado"].astype(float),
                                    marker="o",
                                    linewidth=1.5,
                                    markersize=4,
                                    label=inc_n,
                                    color=ClinicalTheme.CHART_COLORS[inc_n],
                                )
                        ax_evo.axhline(15.0, color="#DC2626", linestyle=":", linewidth=1.0)
                        ax_evo.set_title("Cronología Angular (°)", fontsize=8, fontweight="bold")
                        ax_evo.tick_params(axis="x", rotation=30, labelsize=6)
                        ax_evo.grid(True, linestyle="--", alpha=0.35)
                        ax_evo.legend(fontsize=6)
                    else:
                        ax_evo.text(
                            0.5, 0.5, "Sin desviaciones posturales", ha="center", va="center", fontsize=8
                        )
                        ax_evo.set_axis_off()

                # Sección de Diagnóstico y Anotaciones Clínicas SOAP
                ax_bg.add_patch(
                    matplotlib.patches.FancyBboxPatch(
                        (0.05, 0.08),
                        0.90,
                        0.31,
                        boxstyle="round,pad=0.008",
                        facecolor="#F8FAFC",
                        edgecolor="#CBD5E1",
                        linewidth=1.0,
                        transform=ax_bg.transAxes,
                    )
                )
                ax_bg.text(
                    0.065,
                    0.37,
                    "OBSERVACIONES CLÍNICAS, DIAGNÓSTICO Y NOTAS DEL FISIOTERAPEUTA:",
                    fontsize=9,
                    fontweight="bold",
                    color="#0F172A",
                    transform=ax_bg.transAxes,
                )
                notes_raw = str(profile.get("annotations", "")).strip() or (
                    "Sin observaciones adicionales registradas en esta sesión."
                )
                # Ajustar líneas para que no desborden el recuadro PDF
                wrapped_lines: List[str] = []
                for paragraph in notes_raw.splitlines():
                    if not paragraph.strip():
                        wrapped_lines.append("")
                        continue
                    words = paragraph.split()
                    cur = ""
                    for w_tok in words:
                        if len(cur) + len(w_tok) + 1 <= 96:
                            cur = f"{cur} {w_tok}".strip()
                        else:
                            wrapped_lines.append(cur)
                            cur = w_tok
                    if cur:
                        wrapped_lines.append(cur)

                notes_display = "\n".join(wrapped_lines[:18])
                ax_bg.text(
                    0.065,
                    0.348,
                    notes_display,
                    fontsize=8,
                    color="#1E293B",
                    va="top",
                    transform=ax_bg.transAxes,
                )

                ax_bg.text(
                    0.05,
                    0.035,
                    f"Generado el {dt.datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
                    "Nota: Herramienta tecnológica de apoyo ergonómico y preventivo; no constituye diagnóstico médico automático.",
                    fontsize=7,
                    color="#64748B",
                    transform=ax_bg.transAxes,
                )
                pdf.savefig(fig1)

                # -------------------------------------------------------------
                # PÁGINA 2: PLAN DE EJERCICIOS PERSONALIZADOS SEGÚN PATOLOGÍA
                # -------------------------------------------------------------
                fig2 = Figure(figsize=(8.27, 11.69), dpi=150, facecolor="#FFFFFF")
                ax2 = fig2.add_axes([0, 0, 1, 1])
                ax2.set_axis_off()

                ax2.add_patch(
                    matplotlib.patches.Rectangle(
                        (0.0, 0.915), 1.0, 0.085, facecolor="#0D9488", transform=ax2.transAxes
                    )
                )
                ax2.text(
                    0.05,
                    0.962,
                    "PLAN DE REHABILITACIÓN Y EJERCICIOS TERAPÉUTICOS PERSONALIZADOS",
                    color="#FFFFFF",
                    fontsize=12,
                    fontweight="bold",
                    transform=ax2.transAxes,
                )
                ax2.text(
                    0.05,
                    0.935,
                    f"Paciente: {p_name}  |  Enfoque Clínico: {profile.get('dominant_pathology', 'Higiene Postural Integral')}",
                    color="#CCFBF1",
                    fontsize=8,
                    transform=ax2.transAxes,
                )

                ax2.text(
                    0.05,
                    0.885,
                    "Indicaciones Generales: Realice primero los movimientos de estiramiento para liberar tensión muscular\n"
                    "y continúe con el fortalecimiento (mínimo 3 veces/semana). Suspenda si aparece dolor agudo o irradiado.",
                    fontsize=8,
                    color="#334155",
                    transform=ax2.transAxes,
                )

                y_cursor = 0.845
                if not selected_exercises:
                    dom_key = profile.get("dominant_pathology", INCIDENCE_BACK)
                    if dom_key not in EXERCISE_CATALOG:
                        dom_key = INCIDENCE_BACK
                    selected_exercises = EXERCISE_CATALOG[dom_key]

                for idx_ex, ex in enumerate(selected_exercises[:7], start=1):
                    card_h = 0.105
                    if y_cursor - card_h < 0.06:
                        break
                    badge_col = "#2563EB" if ex["tipo"] == "Estiramiento" else "#0D9488"
                    ax2.add_patch(
                        matplotlib.patches.FancyBboxPatch(
                            (0.05, y_cursor - card_h),
                            0.90,
                            card_h - 0.008,
                            boxstyle="round,pad=0.006",
                            facecolor="#F8FAFC",
                            edgecolor=badge_col,
                            linewidth=1.0,
                            transform=ax2.transAxes,
                        )
                    )
                    ax2.text(
                        0.065,
                        y_cursor - 0.025,
                        f"{idx_ex}. [{ex['tipo'].upper()}]  {ex['nombre']}   —   Dosificación: {ex['dosificacion']}",
                        fontsize=8,
                        fontweight="bold",
                        color="#0F172A",
                        transform=ax2.transAxes,
                    )
                    ax2.text(
                        0.065,
                        y_cursor - 0.044,
                        f"Zona objetivo: {ex['zona']}",
                        fontsize=7,
                        fontweight="bold",
                        color=badge_col,
                        transform=ax2.transAxes,
                    )

                    # Envolver instrucciones
                    instr_words = ex["instrucciones"].split()
                    ilines: List[str] = []
                    iline = ""
                    for wt in instr_words:
                        if len(iline) + len(wt) + 1 <= 104:
                            iline = f"{iline} {wt}".strip()
                        else:
                            ilines.append(iline)
                            iline = wt
                    if iline:
                        ilines.append(iline)

                    ax2.text(
                        0.065,
                        y_cursor - 0.062,
                        "\n".join(ilines[:3]),
                        fontsize=7,
                        color="#334155",
                        va="top",
                        transform=ax2.transAxes,
                    )
                    y_cursor -= card_h + 0.006

                ax2.text(
                    0.05,
                    0.035,
                    "Firma / Sello del Fisioterapeuta: ____________________________________     "
                    "Próximo Control: ____ / ____ / 202__",
                    fontsize=8,
                    fontweight="bold",
                    color="#0F172A",
                    transform=ax2.transAxes,
                )
                pdf.savefig(fig2)

            return True, f"Informe PDF generado correctamente en:\n{output_path}"
        except Exception as exc:
            return False, f"Error al generar el informe PDF: {exc}"


# =============================================================================
# GESTOR DE PERSISTENCIA, RESPALDOS Y VINCULACIÓN LONGITUDINAL DE PACIENTES
# =============================================================================

class ClinicalExcelRepository:
    """
    Lee, sincroniza, enriquece y guarda la información de `registro_higiene_postural.xlsx`:
    - Protección anti-colisión (Race Condition) con `main.py`: antes de guardar cualquier
      edición clínica, fusiona las filas nuevas de `Incidencias` y `Sesiones` escritas en disco.
    - Soporte longitudinal (`ID_Paciente`): agrupa múltiples sesiones pertenecientes a la
      misma persona (por nombre normalizado o ID explícito) para trazar su evolución.
    - Copia de seguridad automática diaria en `/backups/`.
    """

    SHEET_INCIDENCES = "Incidencias"
    SHEET_SESSIONS = "Sesiones"

    def __init__(self, filepath: str = EXCEL_FILEPATH) -> None:
        self.filepath = filepath
        self._lock = threading.RLock()
        self.incidences_df: pd.DataFrame = pd.DataFrame(columns=INCIDENCE_STORAGE_COLUMNS)
        self.sessions_df: pd.DataFrame = pd.DataFrame(columns=SESSION_EXTENDED_COLUMNS)
        self.last_mtime: float = 0.0
        self.load_and_synchronize(persist_enrichment=True)

    def _ensure_workbook_exists(self) -> None:
        if os.path.exists(self.filepath):
            return
        os.makedirs(os.path.dirname(self.filepath), exist_ok=True)
        wb = openpyxl.Workbook()
        ws_inc = wb.active
        ws_inc.title = self.SHEET_INCIDENCES
        ws_inc.append(INCIDENCE_STORAGE_COLUMNS)
        ws_ses = wb.create_sheet(title=self.SHEET_SESSIONS)
        ws_ses.append(SESSION_EXTENDED_COLUMNS)
        wb.save(self.filepath)
        wb.close()

    def _create_daily_backup(self) -> None:
        """Crea un respaldo diario automático antes de sobrescribir cambios clínicos."""
        try:
            if not os.path.exists(self.filepath):
                return
            os.makedirs(BACKUP_DIR, exist_ok=True)
            today_tag = dt.date.today().strftime("%Y%m%d")
            backup_path = os.path.join(BACKUP_DIR, f"backup_postural_{today_tag}.xlsx")
            if not os.path.exists(backup_path):
                shutil.copy2(self.filepath, backup_path)
        except Exception:
            pass

    @staticmethod
    def _normalize_person_key(name: str) -> str:
        return " ".join(str(name or "").strip().lower().split())

    def _read_disk_sheets(self) -> Tuple[pd.DataFrame, pd.DataFrame, bool]:
        """Lee ambas hojas del disco y normaliza columnas faltantes."""
        self._ensure_workbook_exists()
        needs_schema_upgrade = False

        try:
            raw_inc = pd.read_excel(self.filepath, sheet_name=0, engine="openpyxl")
        except Exception:
            raw_inc = pd.DataFrame(columns=INCIDENCE_STORAGE_COLUMNS)

        for col in INCIDENCE_STORAGE_COLUMNS:
            if col not in raw_inc.columns:
                raw_inc[col] = pd.Series(dtype="object")
                needs_schema_upgrade = True

        df_inc = raw_inc[INCIDENCE_STORAGE_COLUMNS].dropna(
            how="all", subset=EXCEL_COLUMNS
        ).copy()

        if not df_inc.empty:
            df_inc["ID_Evento"] = df_inc["ID_Evento"].astype(str).str.strip()
            df_inc["Fecha"] = df_inc["Fecha"].astype(str).str.slice(0, 10)
            df_inc["Hora"] = df_inc["Hora"].astype(str).str.slice(0, 8)
            df_inc["Tipo_Incidencia"] = df_inc["Tipo_Incidencia"].astype(str).str.strip()
            df_inc["Severidad"] = df_inc["Severidad"].astype(str).str.strip()
            df_inc["ID_Sesion"] = (
                df_inc["ID_Sesion"]
                .astype(object)
                .fillna("")
                .astype(str)
                .str.strip()
                .replace("nan", "")
            )
            for ncol in ("Angulo_Detectado", "Umbral_Limite", "Duracion_Segundos"):
                df_inc[ncol] = pd.to_numeric(df_inc[ncol], errors="coerce").fillna(0.0)
        df_inc = df_inc.reset_index(drop=True)

        try:
            raw_ses = pd.read_excel(
                self.filepath, sheet_name=self.SHEET_SESSIONS, engine="openpyxl"
            )
        except Exception:
            raw_ses = pd.DataFrame(columns=SESSION_EXTENDED_COLUMNS)

        for col in SESSION_EXTENDED_COLUMNS:
            if col not in raw_ses.columns:
                raw_ses[col] = pd.Series(dtype="object")
                needs_schema_upgrade = True

        df_ses = raw_ses[SESSION_EXTENDED_COLUMNS].dropna(
            how="all", subset=["ID_Sesion", "Fecha", "Hora_Inicio"]
        ).copy()

        if not df_ses.empty:
            df_ses["ID_Sesion"] = df_ses["ID_Sesion"].astype(str).str.strip()
            df_ses["Fecha"] = df_ses["Fecha"].astype(str).str.slice(0, 10)
            df_ses["Hora_Inicio"] = df_ses["Hora_Inicio"].astype(str).str.slice(0, 8)
            df_ses["Hora_Fin"] = df_ses["Hora_Fin"].astype(str).str.slice(0, 8)
            df_ses["Duracion_Segundos"] = pd.to_numeric(
                df_ses["Duracion_Segundos"], errors="coerce"
            ).fillna(0.0)

            for str_col in (
                "Nombre_Persona",
                "Anotaciones",
                "ID_Paciente",
                "Perfil_Riesgo",
                "Rutina_Prescrita",
            ):
                df_ses[str_col] = (
                    df_ses[str_col]
                    .astype(object)
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .replace("nan", "")
                )

            for eva_col in ("EVA_Pre", "EVA_Post"):
                df_ses[eva_col] = (
                    pd.to_numeric(df_ses[eva_col], errors="coerce")
                    .fillna(0)
                    .clip(0, 10)
                    .astype(int)
                )

            # Asignar nombres por defecto e IDs de Paciente longitudinales
            name_to_pid: Dict[str, str] = {}
            existing_pids = [
                int("".join(ch for ch in str(pid) if ch.isdigit()))
                for pid in df_ses["ID_Paciente"]
                if any(ch.isdigit() for ch in str(pid))
            ]
            next_pid_num = (max(existing_pids) if existing_pids else 0) + 1

            for idx in range(len(df_ses)):
                cur_name = str(df_ses.at[idx, "Nombre_Persona"]).strip()
                if not cur_name:
                    sid = str(df_ses.at[idx, "ID_Sesion"])
                    digits = "".join(ch for ch in sid if ch.isdigit())
                    p_num = int(digits) if digits else (idx + 1)
                    cur_name = f"Paciente {p_num}"
                    df_ses.at[idx, "Nombre_Persona"] = cur_name
                    needs_schema_upgrade = True

                norm_k = self._normalize_person_key(cur_name)
                cur_pid = str(df_ses.at[idx, "ID_Paciente"]).strip()
                if norm_k in name_to_pid:
                    if cur_pid != name_to_pid[norm_k]:
                        df_ses.at[idx, "ID_Paciente"] = name_to_pid[norm_k]
                        needs_schema_upgrade = True
                else:
                    if not cur_pid:
                        cur_pid = f"PAC-{next_pid_num:03d}"
                        next_pid_num += 1
                        df_ses.at[idx, "ID_Paciente"] = cur_pid
                        needs_schema_upgrade = True
                    name_to_pid[norm_k] = cur_pid

                if not str(df_ses.at[idx, "Perfil_Riesgo"]).strip():
                    df_ses.at[idx, "Perfil_Riesgo"] = RISK_PROFILES[0]

        df_ses = df_ses.reset_index(drop=True)
        return df_inc, df_ses, needs_schema_upgrade

    def load_and_synchronize(self, persist_enrichment: bool = True) -> None:
        """
        Carga `Incidencias` y `Sesiones` desde Excel, asigna nombres por defecto,
        vincula pacientes longitudinales (`ID_Paciente`) y enlaza eventos a sus sesiones.
        """
        with self._lock:
            try:
                self.last_mtime = os.path.getmtime(self.filepath)
            except OSError:
                self.last_mtime = 0.0

            df_inc, df_ses, needs_save = self._read_disk_sheets()

            # Evitar IDs de sesión duplicados
            if not df_ses.empty:
                n_before = len(df_ses)
                df_ses = df_ses.drop_duplicates(subset=["ID_Sesion", "Fecha", "Hora_Inicio"]).reset_index(drop=True)
                if len(df_ses) != n_before:
                    needs_save = True

                seen_ids = set()
                used_nums = [
                    int("".join(ch for ch in s_id if ch.isdigit()))
                    for s_id in df_ses["ID_Sesion"].astype(str)
                    if any(ch.isdigit() for ch in s_id)
                ]
                next_free = (max(used_nums) if used_nums else 0) + 1
                for i in range(len(df_ses)):
                    sid_i = str(df_ses.at[i, "ID_Sesion"]).strip()
                    if not sid_i or sid_i in seen_ids:
                        df_ses.at[i, "ID_Sesion"] = f"SES-{next_free:04d}"
                        next_free += 1
                        needs_save = True
                    seen_ids.add(str(df_ses.at[i, "ID_Sesion"]))

            # Vincular automáticamente incidencias sin ID_Sesion hacia su sesión por Fecha + Hora
            if not df_inc.empty:
                known_sids = set(df_ses["ID_Sesion"].tolist()) if not df_ses.empty else set()
                session_windows: List[Dict[str, Any]] = []
                for _, s_row in df_ses.iterrows():
                    t_start = parse_hms_to_seconds(str(s_row["Hora_Inicio"]))
                    t_end = parse_hms_to_seconds(str(s_row["Hora_Fin"]))
                    if t_start is not None and t_end is not None:
                        if t_end < t_start:
                            t_end = t_start + int(float(s_row["Duracion_Segundos"]))
                        session_windows.append(
                            {
                                "sid": str(s_row["ID_Sesion"]),
                                "fecha": str(s_row["Fecha"]),
                                "start": t_start,
                                "end": t_end,
                            }
                        )

                for i_idx in range(len(df_inc)):
                    ev_date = str(df_inc.at[i_idx, "Fecha"])
                    ev_sec = parse_hms_to_seconds(str(df_inc.at[i_idx, "Hora"]))
                    same_date_wins = [w for w in session_windows if w["fecha"] == ev_date]

                    matched_sid = str(df_inc.at[i_idx, "ID_Sesion"]).strip()
                    if same_date_wins and ev_sec is not None:
                        exact_matches = [
                            w for w in same_date_wins if w["start"] <= ev_sec <= w["end"]
                        ]
                        if exact_matches:
                            matched_sid = exact_matches[0]["sid"]
                        elif not matched_sid or matched_sid not in known_sids:
                            best_dist = 10**9
                            for w in same_date_wins:
                                dist = min(abs(ev_sec - w["start"]), abs(ev_sec - w["end"]))
                                if dist < best_dist:
                                    best_dist = dist
                                    matched_sid = w["sid"]
                    elif (not matched_sid or matched_sid not in known_sids) and not df_ses.empty:
                        matched_sid = str(df_ses.iloc[-1]["ID_Sesion"])

                    if matched_sid and matched_sid != str(df_inc.at[i_idx, "ID_Sesion"]).strip():
                        df_inc.at[i_idx, "ID_Sesion"] = matched_sid
                        needs_save = True

                still_unassigned = df_inc[df_inc["ID_Sesion"] == ""]
                if not still_unassigned.empty:
                    next_num = len(df_ses) + 1
                    for fecha_val, grp in still_unassigned.groupby("Fecha"):
                        new_sid = f"SES-{next_num:04d}"
                        h_min = str(grp["Hora"].min())
                        h_max = str(grp["Hora"].max())
                        dur_sum = float(grp["Duracion_Segundos"].sum())
                        new_ses_row = {
                            "ID_Sesion": new_sid,
                            "Fecha": str(fecha_val),
                            "Hora_Inicio": h_min,
                            "Hora_Fin": h_max,
                            "Duracion_Segundos": round(max(dur_sum * 1.25, 30.0), 2),
                            "Nombre_Persona": f"Paciente {next_num}",
                            "Anotaciones": "",
                            "ID_Paciente": f"PAC-{next_num:03d}",
                            "Perfil_Riesgo": RISK_PROFILES[0],
                            "EVA_Pre": 0,
                            "EVA_Post": 0,
                            "Rutina_Prescrita": "",
                        }
                        df_ses = pd.concat(
                            [df_ses, pd.DataFrame([new_ses_row])], ignore_index=True
                        )
                        df_inc.loc[grp.index, "ID_Sesion"] = new_sid
                        next_num += 1
                        needs_save = True

            self.incidences_df = df_inc
            self.sessions_df = df_ses

            if persist_enrichment and needs_save:
                self.save_all_to_excel(merge_disk_first=False)

    def check_external_changes_and_reload(self) -> bool:
        try:
            if not os.path.exists(self.filepath):
                return False
            mtime = os.path.getmtime(self.filepath)
            if abs(mtime - self.last_mtime) > 0.05:
                self.load_and_synchronize(persist_enrichment=True)
                return True
        except Exception:
            pass
        return False

    def update_person_record(
        self,
        session_id: str,
        new_name: str,
        new_notes: str,
        risk_profile: str = RISK_PROFILES[0],
        eva_pre: int = 0,
        eva_post: int = 0,
        prescribed_routine: Optional[str] = None,
    ) -> Tuple[bool, str]:
        """
        Actualiza el expediente clínico de la sesión y vincula automáticamente el `ID_Paciente`
        longitudinal si el nombre coincide con un paciente existente.
        """
        clean_name = new_name.strip()
        if not clean_name:
            return False, "El nombre de la persona/paciente no puede estar vacío."

        with self._lock:
            mask = self.sessions_df["ID_Sesion"] == session_id
            if not mask.any():
                return False, f"No se encontró la sesión {session_id}."

            # Resolver ID_Paciente longitudinal (si ya existe otra sesión con el mismo nombre, compartir ID)
            norm_target = self._normalize_person_key(clean_name)
            same_person_rows = self.sessions_df[
                (self.sessions_df["ID_Sesion"] != session_id)
                & (
                    self.sessions_df["Nombre_Persona"].apply(self._normalize_person_key)
                    == norm_target
                )
            ]
            if not same_person_rows.empty:
                resolved_pid = str(same_person_rows.iloc[0]["ID_Paciente"]).strip()
            else:
                resolved_pid = str(self.sessions_df.loc[mask, "ID_Paciente"].iloc[0]).strip()
                if not resolved_pid:
                    resolved_pid = f"PAC-{len(self.sessions_df):03d}"

            self.sessions_df.loc[mask, "Nombre_Persona"] = clean_name
            self.sessions_df.loc[mask, "ID_Paciente"] = resolved_pid
            self.sessions_df.loc[mask, "Anotaciones"] = new_notes.strip()
            self.sessions_df.loc[mask, "Perfil_Riesgo"] = risk_profile
            self.sessions_df.loc[mask, "EVA_Pre"] = int(np.clip(eva_pre, 0, 10))
            self.sessions_df.loc[mask, "EVA_Post"] = int(np.clip(eva_post, 0, 10))
            if prescribed_routine is not None:
                self.sessions_df.loc[mask, "Rutina_Prescrita"] = prescribed_routine.strip()

            self._create_daily_backup()
            ok, msg = self.save_all_to_excel(merge_disk_first=True)
            return ok, msg

    def create_manual_patient_session(
        self, nombre_persona: str, anotaciones: str = ""
    ) -> Tuple[bool, str, str]:
        with self._lock:
            max_ses = 0
            for raw_sid in self.sessions_df["ID_Sesion"].astype(str):
                digits = "".join(ch for ch in raw_sid if ch.isdigit())
                if digits:
                    max_ses = max(max_ses, int(digits))
            next_idx = max(max_ses + 1, len(self.sessions_df) + 1)
            new_sid = f"SES-{next_idx:04d}"
            now = dt.datetime.now()
            clean_name = nombre_persona.strip() or f"Paciente {next_idx}"

            norm_k = self._normalize_person_key(clean_name)
            existing = self.sessions_df[
                self.sessions_df["Nombre_Persona"].apply(self._normalize_person_key) == norm_k
            ]
            if not existing.empty:
                pid = str(existing.iloc[0]["ID_Paciente"])
            else:
                pid = f"PAC-{next_idx:03d}"

            new_row = {
                "ID_Sesion": new_sid,
                "Fecha": now.strftime("%Y-%m-%d"),
                "Hora_Inicio": now.strftime("%H:%M:%S"),
                "Hora_Fin": now.strftime("%H:%M:%S"),
                "Duracion_Segundos": 0.0,
                "Nombre_Persona": clean_name,
                "Anotaciones": anotaciones.strip(),
                "ID_Paciente": pid,
                "Perfil_Riesgo": RISK_PROFILES[0],
                "EVA_Pre": 0,
                "EVA_Post": 0,
                "Rutina_Prescrita": "",
            }
            self.sessions_df = pd.concat(
                [self.sessions_df, pd.DataFrame([new_row], columns=SESSION_EXTENDED_COLUMNS)],
                ignore_index=True,
            )
            ok, msg = self.save_all_to_excel(merge_disk_first=True)
            return ok, msg, new_sid
    def delete_session_by_id (self, session_id: str) -> Tuple[bool, str]:
        sid = str(session_id or "").strip()
        if not sid:
            return False, "No se seleccionó ninguna sesión válida."

        with self._lock:
            self._create_daily_backup()

            if not self.sessions_df.empty and "ID_Sesion" in self.sessions_df.columns:
                self.sessions_df = self.sessions_df[
                    self.sessions_df["ID_Sesion"].astype(str).str.strip() != sid
                ].copy()

            if not self.incidences_df.empty and "ID_Sesion" in self.incidences_df.columns:
                self.incidences_df = self.incidences_df[
                    self.incidences_df["ID_Sesion"].astype(str).str.strip() != sid
                ].copy()

            return self.save_all_to_excel(merge_disk_first=False)

    def save_all_to_excel(self, merge_disk_first: bool = True) -> Tuple[bool, str]:
        """
        Escribe `Incidencias` y `Sesiones` con formato clínico y protección anti-colisión:
        si `main.py` escribió nuevas incidencias o sesiones mientras el terapeuta editaba,
        las fusiona antes de guardar para no perder ningún dato en vivo.
        """
        with self._lock:
            try:
                if merge_disk_first and os.path.exists(self.filepath):
                    disk_inc, disk_ses, _ = self._read_disk_sheets()
                    if not disk_inc.empty:
                        known_ev = set(self.incidences_df["ID_Evento"].astype(str))
                        new_ev_rows = disk_inc[~disk_inc["ID_Evento"].astype(str).isin(known_ev)]
                        if not new_ev_rows.empty:
                            self.incidences_df = pd.concat(
                                [self.incidences_df, new_ev_rows], ignore_index=True
                            )
                    if not disk_ses.empty:
                        known_ses = set(self.sessions_df["ID_Sesion"].astype(str))
                        new_ses_rows = disk_ses[~disk_ses["ID_Sesion"].astype(str).isin(known_ses)]
                        if not new_ses_rows.empty:
                            self.sessions_df = pd.concat(
                                [self.sessions_df, new_ses_rows], ignore_index=True
                            )

                wb = openpyxl.Workbook()
                ws_inc = wb.active
                ws_inc.title = self.SHEET_INCIDENCES
                ws_ses = wb.create_sheet(title=self.SHEET_SESSIONS)

                header_fill = PatternFill(
                    start_color="0F2942", end_color="0F2942", fill_type="solid"
                )
                header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                header_align = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
                thin_border_side = Side(border_style="thin", color="CBD5E1")
                header_border = Border(
                    left=thin_border_side,
                    right=thin_border_side,
                    top=thin_border_side,
                    bottom=thin_border_side,
                )

                inc_widths = [14, 14, 12, 24, 18, 16, 19, 14, 14]
                ws_inc.append(INCIDENCE_STORAGE_COLUMNS)
                ws_inc.row_dimensions[1].height = 24
                ws_inc.freeze_panes = "A2"
                for c_idx, width in enumerate(inc_widths, start=1):
                    cell = ws_inc.cell(row=1, column=c_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = header_align
                    cell.border = header_border
                    ws_inc.column_dimensions[get_column_letter(c_idx)].width = width

                ses_widths = [14, 14, 14, 14, 18, 25, 44, 14, 28, 11, 11, 38]
                ws_ses.append(SESSION_EXTENDED_COLUMNS)
                ws_ses.row_dimensions[1].height = 24
                ws_ses.freeze_panes = "A2"
                for c_idx, width in enumerate(ses_widths, start=1):
                    cell = ws_ses.cell(row=1, column=c_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = header_align
                    cell.border = header_border
                    ws_ses.column_dimensions[get_column_letter(c_idx)].width = width

                body_side = Side(border_style="thin", color="E2E8F0")
                cell_border = Border(
                    left=body_side, right=body_side, top=body_side, bottom=body_side
                )
                center_align = Alignment(horizontal="center", vertical="center")
                left_align = Alignment(horizontal="left", vertical="center")
                wrap_left_align = Alignment(
                    horizontal="left", vertical="center", wrap_text=True
                )
                body_font = Font(name="Calibri", size=10, color="0F172A")
                bold_person_font = Font(name="Calibri", size=10, bold=True, color="0F2942")

                sev_styles = {
                    SEVERITY_MILD: (
                        PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="854D0E"),
                    ),
                    SEVERITY_MODERATE: (
                        PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="9A3412"),
                    ),
                    SEVERITY_CRITICAL: (
                        PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
                        Font(name="Calibri", size=10, bold=True, color="991B1B"),
                    ),
                }

                for _, row in self.incidences_df.iterrows():
                    vals = [
                        str(row["ID_Evento"]),
                        str(row["Fecha"]),
                        str(row["Hora"]),
                        str(row["Tipo_Incidencia"]),
                        round(float(row["Angulo_Detectado"]), 2),
                        round(float(row["Umbral_Limite"]), 2),
                        round(float(row["Duracion_Segundos"]), 2),
                        str(row["Severidad"]),
                        str(row["ID_Sesion"]),
                    ]
                    ws_inc.append(vals)
                    r_idx = ws_inc.max_row
                    ws_inc.row_dimensions[r_idx].height = 20
                    for c_idx in range(1, len(INCIDENCE_STORAGE_COLUMNS) + 1):
                        c = ws_inc.cell(row=r_idx, column=c_idx)
                        c.font = body_font
                        c.border = cell_border
                        c.alignment = left_align if c_idx == 4 else center_align
                        if c_idx in (5, 6, 7):
                            c.number_format = "0.00"
                    sev_val = str(vals[7])
                    if sev_val in sev_styles:
                        sc = ws_inc.cell(row=r_idx, column=8)
                        sc.fill, sc.font = sev_styles[sev_val]

                for _, srow in self.sessions_df.iterrows():
                    svals = [
                        str(srow["ID_Sesion"]),
                        str(srow["Fecha"]),
                        str(srow["Hora_Inicio"]),
                        str(srow["Hora_Fin"]),
                        round(float(srow["Duracion_Segundos"]), 2),
                        str(srow["Nombre_Persona"]),
                        str(srow["Anotaciones"]),
                        str(srow["ID_Paciente"]),
                        str(srow["Perfil_Riesgo"]),
                        int(srow["EVA_Pre"]),
                        int(srow["EVA_Post"]),
                        str(srow["Rutina_Prescrita"]),
                    ]
                    ws_ses.append(svals)
                    r_idx = ws_ses.max_row
                    ws_ses.row_dimensions[r_idx].height = 22
                    for c_idx in range(1, len(SESSION_EXTENDED_COLUMNS) + 1):
                        c = ws_ses.cell(row=r_idx, column=c_idx)
                        c.border = cell_border
                        if c_idx == 6:
                            c.font = bold_person_font
                            c.alignment = left_align
                        elif c_idx in (7, 9, 12):
                            c.font = body_font
                            c.alignment = wrap_left_align
                        else:
                            c.font = body_font
                            c.alignment = center_align
                        if c_idx == 5:
                            c.number_format = "0.00"

                wb.save(self.filepath)
                wb.close()
                try:
                    self.last_mtime = os.path.getmtime(self.filepath)
                except OSError:
                    pass
                return True, f"Cambios guardados en {EXCEL_FILENAME}"
            except PermissionError:
                return (
                    False,
                    "El archivo Excel está abierto en otro programa con bloqueo de escritura. Ciérrelo e intente de nuevo.",
                )
            except Exception as exc:
                return False, f"Error al guardar en Excel: {exc}"

    # -------------------------------------------------------------------------
    # ANALÍTICA POR SESIÓN, LONGITUDINAL POR PACIENTE Y COHORTE GLOBAL
    # -------------------------------------------------------------------------

    def get_all_person_profiles(self) -> List[Dict[str, Any]]:
        with self._lock:
            ses_df = self.sessions_df.copy()
            inc_df = self.incidences_df.copy()

        profiles: List[Dict[str, Any]] = []
        if ses_df.empty:
            return profiles

        for _, srow in ses_df.iterrows():
            sid = str(srow["ID_Sesion"])
            pid = str(srow["ID_Paciente"]).strip() or "PAC-001"
            p_name = str(srow["Nombre_Persona"]).strip() or sid
            p_notes = str(srow["Anotaciones"]).strip()
            fecha = str(srow["Fecha"])
            h_ini = str(srow["Hora_Inicio"])
            h_fin = str(srow["Hora_Fin"])
            ses_dur = float(srow["Duracion_Segundos"])
            risk_prof = str(srow["Perfil_Riesgo"]).strip() or RISK_PROFILES[0]
            eva_pre = int(srow["EVA_Pre"])
            eva_post = int(srow["EVA_Post"])
            rutina = str(srow["Rutina_Prescrita"]).strip()

            sub_inc = inc_df[inc_df["ID_Sesion"] == sid].copy() if not inc_df.empty else inc_df
            ev_count = int(len(sub_inc))
            bad_dur = float(sub_inc["Duracion_Segundos"].sum()) if not sub_inc.empty else 0.0
            effective_monitored = max(ses_dur, bad_dur)

            if effective_monitored > 1.0:
                bad_ratio = min(1.0, bad_dur / effective_monitored)
                hygiene_pct = max(0.0, 100.0 * (1.0 - 0.85 * bad_ratio))
            else:
                hygiene_pct = 100.0 if ev_count == 0 else 75.0

            by_type: Dict[str, Dict[str, float]] = {}
            for t_name in ALL_INCIDENCES:
                t_df = sub_inc[sub_inc["Tipo_Incidencia"] == t_name] if not sub_inc.empty else sub_inc
                c_val = int(len(t_df))
                d_val = float(t_df["Duracion_Segundos"].sum()) if not t_df.empty else 0.0
                avg_a = float(t_df["Angulo_Detectado"].mean()) if not t_df.empty else 0.0
                max_a = float(t_df["Angulo_Detectado"].max()) if not t_df.empty else 0.0
                by_type[t_name] = {
                    "count": c_val,
                    "duration_sec": d_val,
                    "avg_angle": avg_a,
                    "max_angle": max_a,
                }

            sev_counts = {
                s_name: int((sub_inc["Severidad"] == s_name).sum()) if not sub_inc.empty else 0
                for s_name in ALL_SEVERITIES
            }

            if ev_count > 0:
                dominant_pathology = max(
                    ALL_INCIDENCES,
                    key=lambda k: (by_type[k]["count"], by_type[k]["duration_sec"]),
                )
                mean_angle_all = float(sub_inc["Angulo_Detectado"].mean())
                max_angle_all = float(sub_inc["Angulo_Detectado"].max())
            else:
                dominant_pathology = "Postura Óptima"
                mean_angle_all = 0.0
                max_angle_all = 0.0

            # Triaje visual automático
            if hygiene_pct < 50.0 or sev_counts[SEVERITY_CRITICAL] >= 3:
                triage_level = "ALTA"
            elif hygiene_pct < 75.0 or sev_counts[SEVERITY_CRITICAL] >= 1:
                triage_level = "MEDIA"
            else:
                triage_level = "BAJA"

            profiles.append(
                {
                    "session_id": sid,
                    "patient_id": pid,
                    "person_name": p_name,
                    "annotations": p_notes,
                    "fecha": fecha,
                    "hora_inicio": h_ini,
                    "hora_fin": h_fin,
                    "risk_profile": risk_prof,
                    "eva_pre": eva_pre,
                    "eva_post": eva_post,
                    "prescribed_routine": rutina,
                    "session_duration_sec": ses_dur,
                    "effective_monitored_sec": effective_monitored,
                    "bad_posture_sec": bad_dur,
                    "event_count": ev_count,
                    "hygiene_score_pct": round(hygiene_pct, 1),
                    "dominant_pathology": dominant_pathology,
                    "mean_angle_deg": round(mean_angle_all, 2),
                    "max_angle_deg": round(max_angle_all, 2),
                    "triage_level": triage_level,
                    "by_type": by_type,
                    "severities": sev_counts,
                    "events_df": sub_inc.reset_index(drop=True),
                }
            )

        return profiles

    def get_longitudinal_history_for_patient(self, patient_id: str) -> List[Dict[str, Any]]:
        """Retorna todas las sesiones ordenadas cronológicamente para un mismo `ID_Paciente`."""
        all_p = self.get_all_person_profiles()
        matched = [p for p in all_p if p["patient_id"] == patient_id]
        matched.sort(key=lambda x: (x["fecha"], x["hora_inicio"], x["session_id"]))
        return matched

    def get_cohort_summary(self) -> Dict[str, Any]:
        profiles = self.get_all_person_profiles()
        with self._lock:
            inc_df = self.incidences_df.copy()

        unique_patients = len({p["patient_id"] for p in profiles})
        total_sessions = len(profiles)
        total_events = int(len(inc_df))
        total_monitored_sec = sum(p["effective_monitored_sec"] for p in profiles)
        total_bad_sec = float(inc_df["Duracion_Segundos"].sum()) if not inc_df.empty else 0.0
        avg_hygiene = (
            float(np.mean([p["hygiene_score_pct"] for p in profiles]))
            if profiles
            else 100.0
        )

        pathology_totals: Dict[str, Dict[str, float]] = {}
        for t_name in ALL_INCIDENCES:
            sub = inc_df[inc_df["Tipo_Incidencia"] == t_name] if not inc_df.empty else inc_df
            cnt = int(len(sub))
            dur = float(sub["Duracion_Segundos"].sum()) if not sub.empty else 0.0
            avg_a = float(sub["Angulo_Detectado"].mean()) if not sub.empty else 0.0
            max_a = float(sub["Angulo_Detectado"].max()) if not sub.empty else 0.0
            pct = (cnt / total_events * 100.0) if total_events > 0 else 0.0
            pathology_totals[t_name] = {
                "count": cnt,
                "duration_sec": dur,
                "avg_angle": avg_a,
                "max_angle": max_a,
                "freq_pct": pct,
            }

        if total_events > 0:
            most_frequent_pathology = max(
                ALL_INCIDENCES,
                key=lambda k: (
                    pathology_totals[k]["count"],
                    pathology_totals[k]["duration_sec"],
                ),
            )
        else:
            most_frequent_pathology = "Sin incidencias"

        sev_totals = {
            s_name: int((inc_df["Severidad"] == s_name).sum()) if not inc_df.empty else 0
            for s_name in ALL_SEVERITIES
        }

        return {
            "profiles": profiles,
            "unique_patients": unique_patients,
            "total_people": total_sessions,
            "total_events": total_events,
            "total_monitored_sec": total_monitored_sec,
            "total_bad_sec": total_bad_sec,
            "avg_hygiene_pct": round(avg_hygiene, 1),
            "most_frequent_pathology": most_frequent_pathology,
            "pathology_totals": pathology_totals,
            "severity_totals": sev_totals,
        }


# =============================================================================
# INTERFAZ GRÁFICA PRINCIPAL DEL FISIOTERAPEUTA (`PhysioMotherAppGUI`)
# =============================================================================

class PhysioMotherAppGUI(ctk.CTk):
    """
    App Madre del Fisioterapeuta v2.0 con 4 módulos clínicos integrados:
      1. Expedientes Longitudinales por Paciente / Sesión (Buscador en tiempo real,
         Triaje por color, Escala EVA del Dolor, Exportador PDF y Evolución Longitudinal).
      2. Gráficas Comparativas Multipaciente (Dashboard Cohorte).
      3. Dosificador de Ejercicios Personalizados (Catálogo Healthline 17 ejercicios
         filtrados por patología) + Biblioteca Biomecánica (Hansraj & Nachemson).
      4. Historial Maestro Consolidado (Excel + Lanzador App de Captura).
    """

    def __init__(self, repo: ClinicalExcelRepository) -> None:
        super().__init__()
        self.repo = repo

        ctk.set_appearance_mode("Light")
        ctk.set_default_color_theme("blue")

        self.title(
            "ErgoSagital FisioCare Pro v2.0 — Gestión Clínica Multipaciente, Dosificador de Ejercicios y Reportes PDF"
        )
        self.geometry("1520x930")
        self.minsize(1280, 780)
        self.configure(fg_color=ClinicalTheme.APP_BG)

        self._selected_session_id: Optional[str] = None
        self._active_tab_key: str = "pacientes"
        self._exercise_vars: Dict[str, ctk.BooleanVar] = {}

        self._configure_treeview_styles()
        self._build_main_layout()
        self._build_view_patients()
        self._build_view_comparative_charts()
        self._build_view_clinical_knowledge()
        self._build_view_master_history()

        self._refresh_all_views(select_initial=True)
        self._switch_tab("pacientes")

        self.after(3000, self._auto_sync_loop)

    # -------------------------------------------------------------------------
    # ESTILOS DE TABLAS (`ttk.Treeview`) Y ESTRUCTURA BASE
    # -------------------------------------------------------------------------

    def _configure_treeview_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("default")
        except Exception:
            pass

        style.configure(
            "Physio.Treeview",
            background="#FFFFFF",
            foreground="#0F172A",
            fieldbackground="#FFFFFF",
            rowheight=26,
            font=("Segoe UI", 10),
            borderwidth=0,
        )
        style.configure(
            "Physio.Treeview.Heading",
            background="#0B253C",
            foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padding=(6, 6),
        )
        style.map(
            "Physio.Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#1E3A8A")],
        )
        style.map(
            "Physio.Treeview.Heading",
            background=[("active", "#1C456B")],
        )

    def _build_main_layout(self) -> None:
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.sidebar = ctk.CTkFrame(
            self,
            width=275,
            corner_radius=0,
            fg_color=ClinicalTheme.SIDEBAR_BG,
        )
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        brand_frame = ctk.CTkFrame(
            self.sidebar, fg_color=ClinicalTheme.SIDEBAR_CARD, corner_radius=12
        )
        brand_frame.pack(fill="x", padx=16, pady=(18, 14))

        ctk.CTkLabel(
            brand_frame,
            text="🩺 ErgoSagital FisioCare",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            text_color=ClinicalTheme.SIDEBAR_TEXT,
        ).pack(anchor="w", padx=14, pady=(12, 2))

        ctk.CTkLabel(
            brand_frame,
            text="CLÍNICA Y REHABILITACIÓN v2.0\nExpedientes, Ejercicios y Reportes PDF",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=ClinicalTheme.SIDEBAR_MUTED,
            justify="left",
        ).pack(anchor="w", padx=14, pady=(0, 12))

        ctk.CTkLabel(
            self.sidebar,
            text="MÓDULOS CLÍNICOS",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=ClinicalTheme.SIDEBAR_MUTED,
        ).pack(anchor="w", padx=22, pady=(6, 6))

        self.nav_buttons: Dict[str, ctk.CTkButton] = {}
        nav_items = [
            ("pacientes", "👤  1. Expedientes y Reporte PDF"),
            ("graficas", "📊  2. Gráficas Multipaciente"),
            ("conocimiento", "🏋️  3. Ejercicios y Guía Clínica"),
            ("historial", "📋  4. Historial Maestro Excel"),
        ]
        for key, label in nav_items:
            btn = ctk.CTkButton(
                self.sidebar,
                text=label,
                anchor="w",
                height=44,
                corner_radius=10,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                fg_color="transparent",
                hover_color=ClinicalTheme.SIDEBAR_HOVER,
                text_color=ClinicalTheme.SIDEBAR_TEXT,
                command=lambda k=key: self._switch_tab(k),
            )
            btn.pack(fill="x", padx=14, pady=4)
            self.nav_buttons[key] = btn

        self.sidebar_summary_card = ctk.CTkFrame(
            self.sidebar, fg_color=ClinicalTheme.SIDEBAR_CARD, corner_radius=12
        )
        self.sidebar_summary_card.pack(fill="x", padx=16, pady=(18, 10))

        ctk.CTkLabel(
            self.sidebar_summary_card,
            text="ESTADO DEL CONSULTORIO",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color="#38BDF8",
        ).pack(anchor="w", padx=12, pady=(10, 4))

        self.lbl_sidebar_stats = ctk.CTkLabel(
            self.sidebar_summary_card,
            text="Pacientes únicos: 0\nSesiones grabadas: 0\nIncidencias totales: 0",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=ClinicalTheme.SIDEBAR_TEXT,
            justify="left",
        )
        self.lbl_sidebar_stats.pack(anchor="w", padx=12, pady=(0, 10))

        actions_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        actions_frame.pack(side="bottom", fill="x", padx=14, pady=16)

        ctk.CTkButton(
            actions_frame,
            text="🔄 Sincronizar Datos Ahora",
            height=38,
            corner_radius=8,
            fg_color=ClinicalTheme.TEAL,
            hover_color=ClinicalTheme.TEAL_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._manual_sync,
        ).pack(fill="x", pady=4)

        ctk.CTkButton(
            actions_frame,
            text="🎥 Abrir App de Captura (Evaluar)",
            height=38,
            corner_radius=8,
            fg_color=ClinicalTheme.PRIMARY,
            hover_color=ClinicalTheme.PRIMARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._launch_capture_app,
        ).pack(fill="x", pady=4)

        ctk.CTkButton(
            actions_frame,
            text="📂 Abrir Archivo Excel (.xlsx)",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.SIDEBAR_CARD,
            hover_color=ClinicalTheme.SIDEBAR_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self._open_excel_external,
        ).pack(fill="x", pady=4)

        self.main_container = ctk.CTkFrame(
            self, fg_color=ClinicalTheme.APP_BG, corner_radius=0
        )
        self.main_container.grid(row=0, column=1, sticky="nsew")
        self.main_container.grid_rowconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(0, weight=1)

        self.views: Dict[str, ctk.CTkFrame] = {}
        for k in ("pacientes", "graficas", "conocimiento", "historial"):
            frame = ctk.CTkFrame(
                self.main_container, fg_color=ClinicalTheme.APP_BG, corner_radius=0
            )
            frame.grid(row=0, column=0, sticky="nsew")
            self.views[k] = frame

    def _switch_tab(self, tab_key: str) -> None:
        self._active_tab_key = tab_key
        for k, btn in self.nav_buttons.items():
            if k == tab_key:
                btn.configure(fg_color=ClinicalTheme.SIDEBAR_ACTIVE)
            else:
                btn.configure(fg_color="transparent")
        self.views[tab_key].tkraise()
        if tab_key == "graficas":
            self._render_comparative_charts()

    # =========================================================================
    # VISTA 1: EXPEDIENTES LONGITUDINALES, TRIAJE, EVA DOLOR Y REPORTE PDF
    # =========================================================================

    def _build_view_patients(self) -> None:
        parent = self.views["pacientes"]
        parent.grid_columnconfigure(0, weight=5)
        parent.grid_columnconfigure(1, weight=7)
        parent.grid_rowconfigure(1, weight=1)

        # Encabezado superior con acciones principales
        header = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=16, pady=(14, 8))

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(side="left", padx=16, pady=10)
        ctk.CTkLabel(
            title_box,
            text="Expedientes Clínicos Longitudinales por Paciente",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(anchor="w")
        ctk.CTkLabel(
            title_box,
            text="Busque pacientes, evalúe su evolución entre sesiones, registre escala EVA del dolor y genere reportes PDF con ejercicios personalizados.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=ClinicalTheme.TEXT_SECONDARY,
        ).pack(anchor="w")

        btn_group = ctk.CTkFrame(header, fg_color="transparent")
        btn_group.pack(side="right", padx=16, pady=10)

        ctk.CTkButton(
            btn_group,
            text="📄 Exportar Informe PDF + Ejercicios",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.INDIGO,
            hover_color=ClinicalTheme.INDIGO_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_export_pdf_report,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            btn_group,
            text="➕ Nueva Ficha Manual",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.SECONDARY,
            hover_color=ClinicalTheme.SECONDARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_create_manual_person,
        ).pack(side="left")

        # ---------------- Columna Izquierda: Buscador, Triaje y Editor Clínico ----------------
        left_col = ctk.CTkFrame(parent, fg_color="transparent")
        left_col.grid(row=1, column=0, sticky="nsew", padx=(16, 8), pady=(0, 14))
        left_col.grid_rowconfigure(0, weight=5)
        left_col.grid_rowconfigure(1, weight=7)
        left_col.grid_columnconfigure(0, weight=1)

        # Tarjeta 1: Lista de Sesiones con Buscador Instantáneo y Triaje por Color
        list_card = ctk.CTkFrame(
            left_col,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        list_card.grid(row=0, column=0, sticky="nsew", pady=(0, 8))
        list_card.grid_rowconfigure(2, weight=1)
        list_card.grid_columnconfigure(0, weight=1)

        top_list_bar = ctk.CTkFrame(list_card, fg_color="transparent")
        top_list_bar.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 4))
        ctk.CTkLabel(
            top_list_bar,
            text="👥 Sesiones y Triaje (Rojo: Prioridad Alta | Ámbar: Media)",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(side="left")

        # Buscador en tiempo real
        search_bar = ctk.CTkFrame(list_card, fg_color="transparent")
        search_bar.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))
        self.entry_search_patient = ctk.CTkEntry(
            search_bar,
            height=30,
            placeholder_text="🔍 Buscar por Nombre, ID Paciente (PAC-001), Sesión o Fecha...",
            font=ctk.CTkFont(family="Segoe UI", size=12),
        )
        self.entry_search_patient.pack(side="left", fill="x", expand=True)
        self.entry_search_patient.bind("<KeyRelease>", lambda _e: self._filter_sessions_table())

        tree_frame = tk.Frame(list_card, bg="#FFFFFF")
        tree_frame.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 10))
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        cols_ses = (
            "ID_Paciente",
            "ID_Sesion",
            "Nombre_Persona",
            "Fecha",
            "Incidencias",
            "Higiene",
        )
        self.tree_sessions = ttk.Treeview(
            tree_frame,
            columns=cols_ses,
            show="headings",
            style="Physio.Treeview",
            selectmode="extended",
        )
        headings_ses = {
            "ID_Paciente": ("Paciente", 76, "center"),
            "ID_Sesion": ("Sesión", 76, "center"),
            "Nombre_Persona": ("Nombre de la Persona", 145, "w"),
            "Fecha": ("Fecha", 84, "center"),
            "Incidencias": ("Ev.", 44, "center"),
            "Higiene": ("% Hig.", 66, "center"),
        }
        for col_id, (text_h, width_h, anchor_h) in headings_ses.items():
            self.tree_sessions.heading(col_id, text=text_h)
            self.tree_sessions.column(col_id, width=width_h, anchor=anchor_h)

        # Tags de Triaje Clínico
        self.tree_sessions.tag_configure("TRIAGE_ALTA", background="#FEE2E2", foreground="#991B1B")
        self.tree_sessions.tag_configure("TRIAGE_MEDIA", background="#FEF3C7", foreground="#92400E")
        self.tree_sessions.tag_configure("TRIAGE_BAJA", background="#FFFFFF", foreground="#0F172A")

        sb_ses = ttk.Scrollbar(
            tree_frame, orient="vertical", command=self.tree_sessions.yview
        )
        self.tree_sessions.configure(yscrollcommand=sb_ses.set)
        self.tree_sessions.grid(row=0, column=0, sticky="nsew")
        sb_ses.grid(row=0, column=1, sticky="ns")
        self.tree_sessions.bind("<<TreeviewSelect>>", self._on_session_selected)

        # Tarjeta 2: Editor Clínico (Nombre, Perfil Riesgo, EVA Dolor, Anotaciones SOAP)
        editor_card = ctk.CTkFrame(
            left_col,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        editor_card.grid(row=1, column=0, sticky="nsew")
        editor_card.grid_rowconfigure(5, weight=1)
        editor_card.grid_columnconfigure(0, weight=1)

        top_ed = ctk.CTkFrame(editor_card, fg_color="transparent")
        top_ed.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 2))
        self.lbl_editor_session_badge = ctk.CTkLabel(
            top_ed,
            text="✏️ Expediente Activo — Seleccione una sesión",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=ClinicalTheme.PRIMARY,
        )
        self.lbl_editor_session_badge.pack(side="left")

        # Fila Nombre + Perfil Clínico
        name_risk_row = ctk.CTkFrame(editor_card, fg_color="transparent")
        name_risk_row.grid(row=1, column=0, sticky="ew", padx=14, pady=(2, 4))
        name_risk_row.grid_columnconfigure(0, weight=3)
        name_risk_row.grid_columnconfigure(1, weight=2)

        self.entry_person_name = ctk.CTkEntry(
            name_risk_row,
            height=32,
            placeholder_text="Nombre Completo (si coincide, agrupa sesiones)",
            font=ctk.CTkFont(family="Segoe UI", size=12),
        )
        self.entry_person_name.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.cmb_risk_profile = ctk.CTkOptionMenu(
            name_risk_row,
            values=list(RISK_PROFILES),
            height=32,
            font=ctk.CTkFont(family="Segoe UI", size=11),
        )
        self.cmb_risk_profile.grid(row=0, column=1, sticky="ew")

        # Fila Escala Visual Analógica (EVA 0 - 10)
        eva_row = ctk.CTkFrame(editor_card, fg_color=ClinicalTheme.CARD_ALT_BG, corner_radius=8)
        eva_row.grid(row=2, column=0, sticky="ew", padx=14, pady=(2, 4))
        eva_row.grid_columnconfigure(1, weight=1)
        eva_row.grid_columnconfigure(3, weight=1)

        self.lbl_eva_pre = ctk.CTkLabel(
            eva_row,
            text="EVA Dolor Pre: 0/10",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=ClinicalTheme.TEXT_SECONDARY,
        )
        self.lbl_eva_pre.grid(row=0, column=0, padx=(8, 4), pady=4)
        self.slider_eva_pre = ctk.CTkSlider(
            eva_row,
            from_=0,
            to=10,
            number_of_steps=10,
            height=14,
            command=lambda v: self.lbl_eva_pre.configure(text=f"EVA Dolor Pre: {int(round(v))}/10"),
        )
        self.slider_eva_pre.set(0)
        self.slider_eva_pre.grid(row=0, column=1, sticky="ew", padx=4, pady=4)

        self.lbl_eva_post = ctk.CTkLabel(
            eva_row,
            text="Post: 0/10",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=ClinicalTheme.TEAL,
        )
        self.lbl_eva_post.grid(row=0, column=2, padx=(8, 4), pady=4)
        self.slider_eva_post = ctk.CTkSlider(
            eva_row,
            from_=0,
            to=10,
            number_of_steps=10,
            height=14,
            command=lambda v: self.lbl_eva_post.configure(text=f"Post: {int(round(v))}/10"),
        )
        self.slider_eva_post.set(0)
        self.slider_eva_post.grid(row=0, column=3, sticky="ew", padx=(4, 8), pady=4)

        # Cabecera Anotaciones + Botón Plantilla SOAP + Botón Dosificar Ejercicios
        notes_header = ctk.CTkFrame(editor_card, fg_color="transparent")
        notes_header.grid(row=3, column=0, sticky="ew", padx=14, pady=(2, 2))
        ctk.CTkLabel(
            notes_header,
            text="Notas Clínicas (SOAP) y Rutina Prescrita:",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=ClinicalTheme.TEXT_SECONDARY,
        ).pack(side="left")

        ctk.CTkButton(
            notes_header,
            text="🏋️ Dosificar Ejercicios",
            height=24,
            width=135,
            corner_radius=6,
            fg_color=ClinicalTheme.TEAL,
            hover_color=ClinicalTheme.TEAL_HOVER,
            text_color="#FFFFFF",
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            command=self._open_exercise_prescriber_for_active,
        ).pack(side="right", padx=(4, 0))

        ctk.CTkButton(
            notes_header,
            text="📋 Plantilla SOAP",
            height=24,
            width=112,
            corner_radius=6,
            fg_color="#E2E8F0",
            hover_color="#CBD5E1",
            text_color=ClinicalTheme.TEXT_PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            command=self._insert_clinical_template,
        ).pack(side="right")

        self.txt_annotations = ctk.CTkTextbox(
            editor_card,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            fg_color="#F8FAFC",
            border_width=1,
            border_color=ClinicalTheme.BORDER,
            wrap="word",
        )
        self.txt_annotations.grid(row=5, column=0, sticky="nsew", padx=14, pady=(2, 6))

        btn_bar = ctk.CTkFrame(editor_card, fg_color="transparent")
        btn_bar.grid(row=6, column=0, sticky="ew", padx=14, pady=(0, 10))

        self.btn_save_person = ctk.CTkButton(
            btn_bar,
            text="💾 Guardar Expediente Clínico en Excel",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.SUCCESS,
            hover_color="#15803D",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_save_person_clicked,
        )
        self.btn_save_person.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_delete_session = ctk.CTkButton(
            btn_bar,
            text="🗑️ Eliminar Sesión",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.DANGER,
            hover_color="#B91C1C",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._on_delete_selected_session,
        )
        self.btn_delete_session.pack(side="left", padx=(0, 6))

        self.lbl_save_feedback = ctk.CTkLabel(
            btn_bar,
            text="",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=ClinicalTheme.SUCCESS,
        )
        self.lbl_save_feedback.pack(side="right", padx=(4, 0))

        # ---------------- Columna Derecha: KPIs, Gráfica Longitudinal y Tabla Eventos ----------------
        right_col = ctk.CTkFrame(parent, fg_color="transparent")
        right_col.grid(row=1, column=1, sticky="nsew", padx=(8, 16), pady=(0, 14))
        right_col.grid_rowconfigure(1, weight=5)
        right_col.grid_rowconfigure(2, weight=4)
        right_col.grid_columnconfigure(0, weight=1)

        kpi_row = ctk.CTkFrame(right_col, fg_color="transparent")
        kpi_row.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        for i in range(4):
            kpi_row.grid_columnconfigure(i, weight=1)

        self.person_kpi_labels: Dict[str, Tuple[ctk.CTkLabel, ctk.CTkLabel]] = {}
        kpi_defs = [
            ("duracion", "⏱️ Duración y Controles", "0.0 s", "Controles: 1 sesión"),
            ("higiene", "🛡️ Higiene Postural", "100%", "Tiempo mal: 0.0 s"),
            ("dominante", "⚠️ Patología Dominante", "Ninguna", "0 eventos"),
            ("angulos", "📐 Ángulo Medio / Pico", "0.0° / 0.0°", "EVA Dolor: 0 → 0"),
        ]
        for idx, (k_id, title_str, val_str, sub_str) in enumerate(kpi_defs):
            card = ctk.CTkFrame(
                kpi_row,
                fg_color=ClinicalTheme.CARD_BG,
                corner_radius=10,
                border_width=1,
                border_color=ClinicalTheme.BORDER,
            )
            card.grid(
                row=0,
                column=idx,
                sticky="nsew",
                padx=(0 if idx == 0 else 4, 0 if idx == 3 else 4),
            )
            ctk.CTkLabel(
                card,
                text=title_str,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=ClinicalTheme.TEXT_MUTED,
            ).pack(anchor="w", padx=12, pady=(8, 2))
            v_lbl = ctk.CTkLabel(
                card,
                text=val_str,
                font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
                text_color=ClinicalTheme.TEXT_PRIMARY,
            )
            v_lbl.pack(anchor="w", padx=12)
            s_lbl = ctk.CTkLabel(
                card,
                text=sub_str,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=ClinicalTheme.TEXT_SECONDARY,
            )
            s_lbl.pack(anchor="w", padx=12, pady=(0, 8))
            self.person_kpi_labels[k_id] = (v_lbl, s_lbl)

        chart_card = ctk.CTkFrame(
            right_col,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        chart_card.grid(row=1, column=0, sticky="nsew", pady=(0, 8))
        chart_card.grid_rowconfigure(1, weight=1)
        chart_card.grid_columnconfigure(0, weight=1)

        self.lbl_person_chart_title = ctk.CTkLabel(
            chart_card,
            text="📈 Comportamiento Biomecánico y Evolución Longitudinal del Paciente",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        )
        self.lbl_person_chart_title.grid(row=0, column=0, sticky="w", padx=14, pady=(8, 2))

        self.person_fig = Figure(figsize=(8.2, 3.2), dpi=100, facecolor="#FFFFFF")
        self.person_canvas = FigureCanvasTkAgg(self.person_fig, master=chart_card)
        self.person_canvas.get_tk_widget().grid(
            row=1, column=0, sticky="nsew", padx=10, pady=(0, 8)
        )

        events_card = ctk.CTkFrame(
            right_col,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        events_card.grid(row=2, column=0, sticky="nsew")
        events_card.grid_rowconfigure(1, weight=1)
        events_card.grid_columnconfigure(0, weight=1)

        self.lbl_person_events_title = ctk.CTkLabel(
            events_card,
            text="📋 Registro Detallado de Incidencias de esta Sesión",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        )
        self.lbl_person_events_title.grid(
            row=0, column=0, sticky="w", padx=14, pady=(8, 4)
        )

        ev_tree_frame = tk.Frame(events_card, bg="#FFFFFF")
        ev_tree_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        ev_tree_frame.grid_rowconfigure(0, weight=1)
        ev_tree_frame.grid_columnconfigure(0, weight=1)

        ev_cols = (
            "ID_Evento",
            "Hora",
            "Tipo_Incidencia",
            "Angulo_Detectado",
            "Umbral_Limite",
            "Duracion_Segundos",
            "Severidad",
        )
        self.tree_person_events = ttk.Treeview(
            ev_tree_frame,
            columns=ev_cols,
            show="headings",
            style="Physio.Treeview",
        )
        ev_headings = {
            "ID_Evento": ("ID Evento", 86, "center"),
            "Hora": ("Hora", 80, "center"),
            "Tipo_Incidencia": ("Patología Sagital Detectada", 175, "w"),
            "Angulo_Detectado": ("Ángulo (°)", 88, "center"),
            "Umbral_Limite": ("Umbral (°)", 88, "center"),
            "Duracion_Segundos": ("Duración (s)", 92, "center"),
            "Severidad": ("Severidad", 92, "center"),
        }
        for cid, (htxt, hwid, hanc) in ev_headings.items():
            self.tree_person_events.heading(cid, text=htxt)
            self.tree_person_events.column(cid, width=hwid, anchor=hanc)

        self.tree_person_events.tag_configure(
            SEVERITY_MILD, background="#FEF9C3", foreground="#854D0E"
        )
        self.tree_person_events.tag_configure(
            SEVERITY_MODERATE, background="#FFEDD5", foreground="#9A3412"
        )
        self.tree_person_events.tag_configure(
            SEVERITY_CRITICAL, background="#FEE2E2", foreground="#991B1B"
        )

        sb_ev = ttk.Scrollbar(
            ev_tree_frame, orient="vertical", command=self.tree_person_events.yview
        )
        self.tree_person_events.configure(yscrollcommand=sb_ev.set)
        self.tree_person_events.grid(row=0, column=0, sticky="nsew")
        sb_ev.grid(row=0, column=1, sticky="ns")

    # =========================================================================
    # VISTA 2: GRÁFICAS COMPARATIVAS DE TODAS LAS PERSONAS (DASHBOARD GLOBAL)
    # =========================================================================

    def _build_view_comparative_charts(self) -> None:
        parent = self.views["graficas"]
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(2, weight=1)

        header = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))

        h_left = ctk.CTkFrame(header, fg_color="transparent")
        h_left.pack(side="left", padx=16, pady=10)
        ctk.CTkLabel(
            h_left,
            text="Dashboard Multipaciente — Gráficas Comparativas de Todas las Personas",
            font=ctk.CTkFont(family="Segoe UI", size=19, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(anchor="w")
        ctk.CTkLabel(
            h_left,
            text="Comparación poblacional automática entre todas las personas/sesiones registradas con sus nombres personalizados.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=ClinicalTheme.TEXT_SECONDARY,
        ).pack(anchor="w")

        ctk.CTkButton(
            header,
            text="🔄 Actualizar Gráficas Globales",
            height=36,
            corner_radius=8,
            fg_color=ClinicalTheme.PRIMARY,
            hover_color=ClinicalTheme.PRIMARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self._render_comparative_charts,
        ).pack(side="right", padx=16, pady=10)

        cohort_kpi_frame = ctk.CTkFrame(parent, fg_color="transparent")
        cohort_kpi_frame.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 8))
        for i in range(4):
            cohort_kpi_frame.grid_columnconfigure(i, weight=1)

        self.cohort_kpi_labels: Dict[str, Tuple[ctk.CTkLabel, ctk.CTkLabel]] = {}
        c_defs = [
            ("personas", "👥 Pacientes / Sesiones", "0", "Tiempo total: 0 s"),
            ("incidencias", "🚨 Total Incidencias Cohorte", "0", "Tiempo en anomalía: 0 s"),
            ("patologia", "🔥 Patología Más Frecuente", "N/D", "Prevalencia global"),
            ("higiene", "🏆 Higiene Postural Media", "100%", "Promedio entre pacientes"),
        ]
        for idx, (cid, ctitle, cval, csub) in enumerate(c_defs):
            card = ctk.CTkFrame(
                cohort_kpi_frame,
                fg_color=ClinicalTheme.CARD_BG,
                corner_radius=10,
                border_width=1,
                border_color=ClinicalTheme.BORDER,
            )
            card.grid(
                row=0,
                column=idx,
                sticky="nsew",
                padx=(0 if idx == 0 else 5, 0 if idx == 3 else 5),
            )
            ctk.CTkLabel(
                card,
                text=ctitle,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=ClinicalTheme.TEXT_MUTED,
            ).pack(anchor="w", padx=14, pady=(8, 2))
            vl = ctk.CTkLabel(
                card,
                text=cval,
                font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
                text_color=ClinicalTheme.TEXT_PRIMARY,
            )
            vl.pack(anchor="w", padx=14)
            sl = ctk.CTkLabel(
                card,
                text=csub,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=ClinicalTheme.TEXT_SECONDARY,
            )
            sl.pack(anchor="w", padx=14, pady=(0, 8))
            self.cohort_kpi_labels[cid] = (vl, sl)

        canvas_card = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        canvas_card.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 14))
        canvas_card.grid_rowconfigure(0, weight=1)
        canvas_card.grid_columnconfigure(0, weight=1)

        self.cohort_fig = Figure(figsize=(12.5, 6.6), dpi=100, facecolor="#FFFFFF")
        self.cohort_canvas = FigureCanvasTkAgg(self.cohort_fig, master=canvas_card)
        self.cohort_canvas.get_tk_widget().grid(
            row=0, column=0, sticky="nsew", padx=10, pady=10
        )

    # =========================================================================
    # VISTA 3: DOSIFICADOR DE EJERCICIOS PERSONALIZADOS + BIBLIOTECA CLÍNICA
    # =========================================================================

    def _build_view_clinical_knowledge(self) -> None:
        parent = self.views["conocimiento"]
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))

        h_box = ctk.CTkFrame(header, fg_color="transparent")
        h_box.pack(side="left", padx=16, pady=10)
        ctk.CTkLabel(
            h_box,
            text="🏋️ Dosificador de Ejercicios Terapéuticos y Guía Biomecánica (Healthline + Hansraj/Nachemson)",
            font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(anchor="w")
        ctk.CTkLabel(
            h_box,
            text="Seleccione los ejercicios de estiramiento y fortalecimiento acordes a la patología del paciente activo para incluirlos en su expediente y reporte PDF.",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=ClinicalTheme.TEXT_SECONDARY,
        ).pack(anchor="w")

        btn_box = ctk.CTkFrame(header, fg_color="transparent")
        btn_box.pack(side="right", padx=16, pady=10)

        ctk.CTkButton(
            btn_box,
            text="🎯 Auto-Seleccionar según Patología del Paciente",
            height=34,
            corner_radius=8,
            fg_color=ClinicalTheme.TEAL,
            hover_color=ClinicalTheme.TEAL_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=self._auto_select_exercises_for_active_patient,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            btn_box,
            text="💾 Guardar Rutina en Expediente",
            height=34,
            corner_radius=8,
            fg_color=ClinicalTheme.PRIMARY,
            hover_color=ClinicalTheme.PRIMARY_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=self._save_selected_exercises_to_patient,
        ).pack(side="left")

        scroll = ctk.CTkScrollableFrame(
            parent, fg_color="transparent", corner_radius=0
        )
        scroll.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 14))
        scroll.grid_columnconfigure(0, weight=1)

        self._exercise_vars.clear()

        for idx, inc_name in enumerate(ALL_INCIDENCES):
            info = CLINICAL_KNOWLEDGE_BASE[inc_name]
            card = ctk.CTkFrame(
                scroll,
                fg_color=ClinicalTheme.CARD_BG,
                corner_radius=12,
                border_width=2,
                border_color=info["color"],
            )
            card.grid(row=idx, column=0, sticky="ew", pady=(0, 14))
            card.grid_columnconfigure(0, weight=1)
            card.grid_columnconfigure(1, weight=1)

            banner = ctk.CTkFrame(card, fg_color=info["color"], corner_radius=8)
            banner.grid(row=0, column=0, columnspan=2, sticky="ew", padx=12, pady=(12, 8))

            ctk.CTkLabel(
                banner,
                text=f"🩺  {inc_name.upper()}   —   {info['codigo_clinico']}",
                font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
                text_color="#FFFFFF",
            ).pack(side="left", padx=14, pady=8)

            ctk.CTkButton(
                banner,
                text="➕ Anexar Protocolo Completo al Expediente",
                height=28,
                corner_radius=6,
                fg_color="#FFFFFF",
                hover_color="#E2E8F0",
                text_color=info["color"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda p=inc_name: self._append_protocol_to_active_patient(p),
            ).pack(side="right", padx=12, pady=6)

            # Subtarjeta Izquierda: Biomecánica + Cargas Raquídeas + Cadenas Musculares
            b1 = self._create_knowledge_subcard(
                card,
                "📐 Fundamento Biomecánico, Carga Raquídea y Desbalance Muscular",
                f"{info['definicion_biomecanica']}\n\n"
                f"{info['carga_raquidea_hansraj']}\n\n"
                f"MÚSCULOS ACORTADOS (Estirar):\n{info['musculos_acortados']}\n\n"
                f"MÚSCULOS INHIBIDOS (Fortalecer):\n{info['musculos_inhibidos']}",
            )
            b1.grid(row=1, column=0, sticky="nsew", padx=(12, 6), pady=(4, 12))

            # Subtarjeta Derecha: Selector Interactivo de Ejercicios (Estiramiento + Fortalecimiento)
            ex_panel = ctk.CTkFrame(
                card,
                fg_color=ClinicalTheme.CARD_ALT_BG,
                corner_radius=8,
                border_width=1,
                border_color=ClinicalTheme.BORDER,
            )
            ex_panel.grid(row=1, column=1, sticky="nsew", padx=(6, 12), pady=(4, 12))

            ctk.CTkLabel(
                ex_panel,
                text=f"🏋️ Ejercicios Específicos para {inc_name} (Marque para recetar):",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=ClinicalTheme.TEXT_PRIMARY,
            ).pack(anchor="w", padx=12, pady=(8, 6))

            for ex in EXERCISE_CATALOG[inc_name]:
                var = ctk.BooleanVar(value=False)
                self._exercise_vars[ex["id"]] = var
                row_ex = ctk.CTkFrame(ex_panel, fg_color="#FFFFFF", corner_radius=6)
                row_ex.pack(fill="x", padx=10, pady=3)

                tag_col = "#2563EB" if ex["tipo"] == "Estiramiento" else "#0D9488"
                chk = ctk.CTkCheckBox(
                    row_ex,
                    text=f"[{ex['tipo']}] {ex['nombre']}  ({ex['dosificacion']})",
                    variable=var,
                    font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                    text_color=ClinicalTheme.TEXT_PRIMARY,
                    fg_color=tag_col,
                )
                chk.pack(anchor="w", padx=8, pady=(5, 2))

                ctk.CTkLabel(
                    row_ex,
                    text=f"Zona: {ex['zona']} — {ex['instrucciones']}",
                    font=ctk.CTkFont(family="Segoe UI", size=10),
                    text_color=ClinicalTheme.TEXT_SECONDARY,
                    justify="left",
                    wraplength=510,
                ).pack(anchor="w", padx=32, pady=(0, 5))

    def _create_knowledge_subcard(
        self, parent: ctk.CTkFrame, title: str, body: str
    ) -> ctk.CTkFrame:
        sub = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_ALT_BG,
            corner_radius=8,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        ctk.CTkLabel(
            sub,
            text=title,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(anchor="w", padx=12, pady=(8, 4))
        ctk.CTkLabel(
            sub,
            text=body,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=ClinicalTheme.TEXT_SECONDARY,
            justify="left",
            wraplength=520,
        ).pack(anchor="w", padx=12, pady=(0, 10))
        return sub

    # =========================================================================
    # VISTA 4: HISTORIAL MAESTRO CONSOLIDADO (TODAS LAS PERSONAS)
    # =========================================================================

    def _build_view_master_history(self) -> None:
        parent = self.views["historial"]
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=1)

        filter_bar = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        filter_bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))

        ctk.CTkLabel(
            filter_bar,
            text="Persona / Paciente:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(side="left", padx=(14, 6), pady=12)

        self.cmb_master_person = ctk.CTkOptionMenu(
            filter_bar,
            values=["Todas las personas"],
            width=210,
            command=lambda _: self._populate_master_history_table(),
        )
        self.cmb_master_person.pack(side="left", padx=(0, 14), pady=12)

        ctk.CTkLabel(
            filter_bar,
            text="Patología:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(side="left", padx=(4, 6), pady=12)

        self.cmb_master_type = ctk.CTkOptionMenu(
            filter_bar,
            values=["Todas", *ALL_INCIDENCES],
            width=175,
            command=lambda _: self._populate_master_history_table(),
        )
        self.cmb_master_type.pack(side="left", padx=(0, 14), pady=12)

        ctk.CTkLabel(
            filter_bar,
            text="Severidad:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=ClinicalTheme.TEXT_PRIMARY,
        ).pack(side="left", padx=(4, 6), pady=12)

        self.cmb_master_sev = ctk.CTkOptionMenu(
            filter_bar,
            values=["Todas", *ALL_SEVERITIES],
            width=130,
            command=lambda _: self._populate_master_history_table(),
        )
        self.cmb_master_sev.pack(side="left", padx=(0, 14), pady=12)

        self.lbl_master_count = ctk.CTkLabel(
            filter_bar,
            text="0 registros",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=ClinicalTheme.PRIMARY,
        )
        self.lbl_master_count.pack(side="right", padx=16, pady=12)

        table_card = ctk.CTkFrame(
            parent,
            fg_color=ClinicalTheme.CARD_BG,
            corner_radius=12,
            border_width=1,
            border_color=ClinicalTheme.BORDER,
        )
        table_card.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 14))
        table_card.grid_rowconfigure(0, weight=1)
        table_card.grid_columnconfigure(0, weight=1)

        t_frame = tk.Frame(table_card, bg="#FFFFFF")
        t_frame.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        t_frame.grid_rowconfigure(0, weight=1)
        t_frame.grid_columnconfigure(0, weight=1)

        m_cols = (
            "ID_Evento",
            "ID_Sesion",
            "Nombre_Persona",
            "Fecha",
            "Hora",
            "Tipo_Incidencia",
            "Angulo_Detectado",
            "Umbral_Limite",
            "Duracion_Segundos",
            "Severidad",
        )
        self.tree_master = ttk.Treeview(
            t_frame,
            columns=m_cols,
            show="headings",
            style="Physio.Treeview",
        )
        m_headings = {
            "ID_Evento": ("ID Evento", 90, "center"),
            "ID_Sesion": ("Sesión", 85, "center"),
            "Nombre_Persona": ("Nombre de la Persona", 170, "w"),
            "Fecha": ("Fecha", 95, "center"),
            "Hora": ("Hora", 85, "center"),
            "Tipo_Incidencia": ("Patología Sagital", 170, "w"),
            "Angulo_Detectado": ("Ángulo Detectado (°)", 130, "center"),
            "Umbral_Limite": ("Umbral Límite (°)", 120, "center"),
            "Duracion_Segundos": ("Duración (s)", 105, "center"),
            "Severidad": ("Severidad", 100, "center"),
        }
        for cid, (htxt, hwid, hanc) in m_headings.items():
            self.tree_master.heading(cid, text=htxt)
            self.tree_master.column(cid, width=hwid, anchor=hanc)

        self.tree_master.tag_configure(
            SEVERITY_MILD, background="#FEF9C3", foreground="#854D0E"
        )
        self.tree_master.tag_configure(
            SEVERITY_MODERATE, background="#FFEDD5", foreground="#9A3412"
        )
        self.tree_master.tag_configure(
            SEVERITY_CRITICAL, background="#FEE2E2", foreground="#991B1B"
        )

        sb_m = ttk.Scrollbar(
            t_frame, orient="vertical", command=self.tree_master.yview
        )
        self.tree_master.configure(yscrollcommand=sb_m.set)
        self.tree_master.grid(row=0, column=0, sticky="nsew")
        sb_m.grid(row=0, column=1, sticky="ns")

    # =========================================================================
    # LÓGICA DE INTERACCIÓN, DOSIFICACIÓN, REPORTES PDF Y GRÁFICAS
    # =========================================================================

    def _refresh_all_views(self, select_initial: bool = False) -> None:
        summary = self.repo.get_cohort_summary()
        profiles = summary["profiles"]

        self.lbl_sidebar_stats.configure(
            text=(
                f"Pacientes únicos: {summary['unique_patients']}\n"
                f"Sesiones grabadas: {summary['total_people']}\n"
                f"Incidencias totales: {summary['total_events']}\n"
                f"Higiene media: {summary['avg_hygiene_pct']:.1f}%"
            )
        )

        self._filter_sessions_table()

        if profiles:
            valid_sids = [p["session_id"] for p in profiles]
            if (
                select_initial
                or self._selected_session_id is None
                or self._selected_session_id not in valid_sids
            ):
                self._selected_session_id = profiles[-1]["session_id"]

            if self.tree_sessions.exists(self._selected_session_id):
                self.tree_sessions.selection_set(self._selected_session_id)
                self.tree_sessions.see(self._selected_session_id)
            self._display_selected_person_details(self._selected_session_id)

        person_options = ["Todas las personas"] + [
            f"{p['session_id']} | {p['person_name']}" for p in profiles
        ]
        cur_val = self.cmb_master_person.get()
        self.cmb_master_person.configure(values=person_options)
        if cur_val not in person_options:
            self.cmb_master_person.set("Todas las personas")

        self._populate_master_history_table()
        self._render_comparative_charts()

    def _filter_sessions_table(self) -> None:
        query = (
            self.entry_search_patient.get().strip().lower()
            if hasattr(self, "entry_search_patient")
            else ""
        )
        profiles = self.repo.get_all_person_profiles()

        for item in self.tree_sessions.get_children():
            self.tree_sessions.delete(item)

        for p in profiles:
            haystack = (
                f"{p['patient_id']} {p['session_id']} {p['person_name']} {p['fecha']} {p['dominant_pathology']}"
            ).lower()
            if query and query not in haystack:
                continue

            sid = p["session_id"]
            triage_tag = f"TRIAGE_{p['triage_level']}"
            self.tree_sessions.insert(
                "",
                "end",
                iid=sid,
                values=(
                    p["patient_id"],
                    sid,
                    p["person_name"],
                    p["fecha"],
                    p["event_count"],
                    f"{p['hygiene_score_pct']:.1f}%",
                ),
                tags=(triage_tag,),
            )

    def _on_session_selected(self, _event: Any = None) -> None:
        sel = self.tree_sessions.selection()
        if not sel:
            return
        sid = str(sel[0])
        if sid != self._selected_session_id:
            self._selected_session_id = sid
            self.lbl_save_feedback.configure(text="")
        self._display_selected_person_details(sid)

    def _display_selected_person_details(self, session_id: str) -> None:
        profiles = self.repo.get_all_person_profiles()
        prof = next((p for p in profiles if p["session_id"] == session_id), None)
        if prof is None:
            return

        long_sessions = self.repo.get_longitudinal_history_for_patient(prof["patient_id"])

        self.lbl_editor_session_badge.configure(
            text=(
                f"✏️ {prof['patient_id']} | {prof['session_id']} "
                f"({prof['fecha']} | {prof['hora_inicio']}-{prof['hora_fin']})"
            )
        )
        self.entry_person_name.delete(0, "end")
        self.entry_person_name.insert(0, prof["person_name"])

        if prof["risk_profile"] in RISK_PROFILES:
            self.cmb_risk_profile.set(prof["risk_profile"])
        else:
            self.cmb_risk_profile.set(RISK_PROFILES[0])

        self.slider_eva_pre.set(prof["eva_pre"])
        self.lbl_eva_pre.configure(text=f"EVA Dolor Pre: {prof['eva_pre']}/10")
        self.slider_eva_post.set(prof["eva_post"])
        self.lbl_eva_post.configure(text=f"Post: {prof['eva_post']}/10")

        self.txt_annotations.delete("1.0", "end")
        if prof["annotations"]:
            self.txt_annotations.insert("1.0", prof["annotations"])

        # Sincronizar checkboxes del dosificador con la rutina guardada de esta sesión
        saved_ids = {
            tok.strip() for tok in prof["prescribed_routine"].split(",") if tok.strip()
        }
        for ex_id, bvar in self._exercise_vars.items():
            bvar.set(ex_id in saved_ids)

        # KPIs
        v_dur, s_dur = self.person_kpi_labels["duracion"]
        v_dur.configure(text=format_seconds_human(prof["effective_monitored_sec"]))
        s_dur.configure(text=f"Controles del paciente: {len(long_sessions)} sesión(es)")

        v_hig, s_hig = self.person_kpi_labels["higiene"]
        h_score = prof["hygiene_score_pct"]
        v_hig.configure(
            text=f"{h_score:.1f}%",
            text_color=(
                ClinicalTheme.SUCCESS
                if h_score >= 75.0
                else (ClinicalTheme.WARNING if h_score >= 50.0 else ClinicalTheme.DANGER)
            ),
        )
        s_hig.configure(
            text=f"Mala postura: {format_seconds_human(prof['bad_posture_sec'])}"
        )

        v_dom, s_dom = self.person_kpi_labels["dominante"]
        v_dom.configure(text=prof["dominant_pathology"])
        s_dom.configure(text=f"Sesión actual: {prof['event_count']} eventos")

        v_ang, s_ang = self.person_kpi_labels["angulos"]
        v_ang.configure(
            text=f"{prof['mean_angle_deg']:.1f}° / Máx {prof['max_angle_deg']:.1f}°"
        )
        s_ang.configure(
            text=f"EVA Dolor: {prof['eva_pre']}/10 → {prof['eva_post']}/10"
        )

        # Tabla de incidencias
        self.lbl_person_events_title.configure(
            text=f"📋 Registro de Incidencias de {prof['person_name']} ({prof['session_id']}) — {prof['event_count']} eventos"
        )
        for item in self.tree_person_events.get_children():
            self.tree_person_events.delete(item)

        ev_df: pd.DataFrame = prof["events_df"]
        if not ev_df.empty:
            for _, erow in ev_df.iterrows():
                sev_str = str(erow["Severidad"])
                self.tree_person_events.insert(
                    "",
                    "end",
                    values=(
                        str(erow["ID_Evento"]),
                        str(erow["Hora"]),
                        str(erow["Tipo_Incidencia"]),
                        f"{float(erow['Angulo_Detectado']):.2f}°",
                        f"{float(erow['Umbral_Limite']):.1f}°",
                        f"{float(erow['Duracion_Segundos']):.2f} s",
                        sev_str,
                    ),
                    tags=(sev_str,) if sev_str in ALL_SEVERITIES else (),
                )

        self._render_person_individual_chart(prof, long_sessions)

    def _render_person_individual_chart(
        self, prof: Dict[str, Any], long_sessions: List[Dict[str, Any]]
    ) -> None:
        self.lbl_person_chart_title.configure(
            text=f"📈 Perfil Biomecánico ({prof['session_id']}) y Evolución Longitudinal ({prof['patient_id']})"
        )
        self.person_fig.clear()
        ax1 = self.person_fig.add_subplot(1, 2, 1)
        ax2 = self.person_fig.add_subplot(1, 2, 2)

        # Subplot 1: Desglose de la sesión activa
        short_labels = ["Cuello\nAdelantado", "Espalda\nCurva", "Hombros\nAdelantados"]
        counts = [prof["by_type"][k]["count"] for k in ALL_INCIDENCES]
        durs = [prof["by_type"][k]["duration_sec"] for k in ALL_INCIDENCES]
        colors = [ClinicalTheme.CHART_COLORS[k] for k in ALL_INCIDENCES]

        x = np.arange(len(ALL_INCIDENCES))
        bars = ax1.bar(x, counts, color=colors, width=0.52, edgecolor="#1E293B", linewidth=0.6)
        ax1.set_xticks(x)
        ax1.set_xticklabels(short_labels, fontsize=8, fontweight="bold")
        ax1.set_ylabel("N° Eventos", fontsize=8, color="#334155")
        ax1.set_title("Sesión Actual: Eventos por Patología", fontsize=9, fontweight="bold", color="#0F172A")
        ax1.grid(axis="y", linestyle="--", alpha=0.35)
        ax1.set_ylim(0, max(max(counts) * 1.32, 3))

        for bar, c_val, d_val in zip(bars, counts, durs):
            ax1.text(
                bar.get_x() + bar.get_width() / 2.0,
                bar.get_height() + 0.12,
                f"{c_val} ev\n({d_val:.1f}s)",
                ha="center",
                va="bottom",
                fontsize=7,
                fontweight="bold",
                color="#0F172A",
            )

        # Subplot 2: Si el paciente tiene >=2 sesiones, mostrar curva longitudinal de rehabilitación;
        # si solo tiene 1 sesión, mostrar cronología angular de esa sesión.
        if len(long_sessions) >= 2:
            s_lbls = [f"{s['session_id']}\n{s['fecha'][5:]}" for s in long_sessions]
            h_vals = [s["hygiene_score_pct"] for s in long_sessions]
            a_vals = [s["mean_angle_deg"] for s in long_sessions]
            xs = np.arange(len(s_lbls))

            ax2.plot(
                xs, h_vals, marker="o", linewidth=2.2, color="#16A34A", label="% Higiene Postural"
            )
            ax2.plot(
                xs, a_vals, marker="s", linewidth=2.0, color="#2563EB", label="Ángulo Medio (°)"
            )
            for xi, hv, av in zip(xs, h_vals, a_vals):
                ax2.text(xi, hv + 2.5, f"{hv:.0f}%", ha="center", fontsize=7, color="#15803D", fontweight="bold")
                ax2.text(xi, av + 2.0, f"{av:.1f}°", ha="center", fontsize=7, color="#1D4ED8")

            ax2.set_xticks(xs)
            ax2.set_xticklabels(s_lbls, fontsize=7)
            ax2.set_ylim(0, 115)
            ax2.set_title(
                f"Evolución Longitudinal ({len(long_sessions)} Controles)",
                fontsize=9,
                fontweight="bold",
                color="#0F172A",
            )
            ax2.grid(True, linestyle="--", alpha=0.35)
            ax2.legend(fontsize=7, loc="lower right")
        else:
            ev_df: pd.DataFrame = prof["events_df"]
            if not ev_df.empty:
                for inc_name in ALL_INCIDENCES:
                    sub = ev_df[ev_df["Tipo_Incidencia"] == inc_name]
                    if not sub.empty:
                        ax2.plot(
                            sub["Hora"].astype(str),
                            sub["Angulo_Detectado"].astype(float),
                            marker="o",
                            linewidth=1.8,
                            markersize=5,
                            label=inc_name,
                            color=ClinicalTheme.CHART_COLORS[inc_name],
                        )
                ax2.axhline(
                    15.0,
                    color="#EF4444",
                    linestyle=":",
                    linewidth=1.1,
                    label="Umbral Ref (14°-15°)",
                )
                ax2.set_title("Cronología de Ángulos en la Sesión (°)", fontsize=9, fontweight="bold", color="#0F172A")
                ax2.set_ylabel("Ángulo (°)", fontsize=8, color="#334155")
                ax2.tick_params(axis="x", rotation=28, labelsize=7)
                ax2.grid(True, linestyle="--", alpha=0.35)
                ax2.legend(fontsize=7, loc="upper right", framealpha=0.88)
            else:
                ax2.text(
                    0.5,
                    0.5,
                    "Sesión 100% Ergonómica\n(0 anomalías registradas)",
                    ha="center",
                    va="center",
                    fontsize=10,
                    color="#16A34A",
                    fontweight="bold",
                )
                ax2.set_axis_off()

        self.person_fig.tight_layout(pad=1.4)
        self.person_canvas.draw_idle()

    def _get_currently_selected_exercises(self) -> List[Dict[str, str]]:
        chosen: List[Dict[str, str]] = []
        for inc_name in ALL_INCIDENCES:
            for ex in EXERCISE_CATALOG[inc_name]:
                var = self._exercise_vars.get(ex["id"])
                if var is not None and var.get():
                    chosen.append(ex)
        return chosen

    def _auto_select_exercises_for_active_patient(self) -> None:
        if not self._selected_session_id:
            return
        profiles = self.repo.get_all_person_profiles()
        prof = next((p for p in profiles if p["session_id"] == self._selected_session_id), None)
        if prof is None:
            return

        dom = prof["dominant_pathology"]
        target_key = dom if dom in EXERCISE_CATALOG else INCIDENCE_BACK

        for bvar in self._exercise_vars.values():
            bvar.set(False)
        for ex in EXERCISE_CATALOG[target_key]:
            if ex["id"] in self._exercise_vars:
                self._exercise_vars[ex["id"]].set(True)

        messagebox.showinfo(
            "Rutina Auto-Seleccionada",
            f"Se han marcado {len(EXERCISE_CATALOG[target_key])} ejercicios de estiramiento y "
            f"fortalecimiento específicos para: {target_key}.\n\n"
            "Pulse 'Guardar Rutina en Expediente' para vincularlos al paciente.",
        )

    def _save_selected_exercises_to_patient(self) -> None:
        if not self._selected_session_id:
            return
        chosen = self._get_currently_selected_exercises()
        if not chosen:
            messagebox.showwarning(
                "Sin Ejercicios Seleccionados",
                "Marque al menos un ejercicio en el catálogo o use 'Auto-Seleccionar'.",
            )
            return

        ids_csv = ",".join(ex["id"] for ex in chosen)
        summary_lines = ["[RUTINA DE EJERCICIOS PRESCRITA]"]
        for i, ex in enumerate(chosen, start=1):
            summary_lines.append(
                f"{i}. [{ex['tipo']}] {ex['nombre']} — {ex['dosificacion']}"
            )
        routine_block = "\n".join(summary_lines)

        existing_notes = self.txt_annotations.get("1.0", "end").strip()
        if "[RUTINA DE EJERCICIOS PRESCRITA]" in existing_notes:
            base_notes = existing_notes.split("[RUTINA DE EJERCICIOS PRESCRITA]")[0].strip()
        else:
            base_notes = existing_notes

        combined_notes = f"{base_notes}\n\n{routine_block}".strip()
        self.txt_annotations.delete("1.0", "end")
        self.txt_annotations.insert("1.0", combined_notes)

        p_name = self.entry_person_name.get().strip() or self._selected_session_id
        ok, msg = self.repo.update_person_record(
            session_id=self._selected_session_id,
            new_name=p_name,
            new_notes=combined_notes,
            risk_profile=self.cmb_risk_profile.get(),
            eva_pre=int(round(self.slider_eva_pre.get())),
            eva_post=int(round(self.slider_eva_post.get())),
            prescribed_routine=ids_csv,
        )
        if ok:
            self._refresh_all_views(select_initial=False)
            self._switch_tab("pacientes")
            self.lbl_save_feedback.configure(
                text=f"✔ Rutina ({len(chosen)} ej.) guardada",
                text_color=ClinicalTheme.SUCCESS,
            )
        else:
            messagebox.showerror("Error", msg)

    def _open_exercise_prescriber_for_active(self) -> None:
        self._switch_tab("conocimiento")
        self._auto_select_exercises_for_active_patient()

    def _on_export_pdf_report(self) -> None:
        if not self._selected_session_id:
            messagebox.showwarning(
                "Seleccione un Paciente",
                "Seleccione primero una sesión en la tabla izquierda para generar su informe PDF.",
            )
            return

        # Guardar cambios recientes antes de exportar
        self._on_save_person_clicked(silent=True)

        profiles = self.repo.get_all_person_profiles()
        prof = next((p for p in profiles if p["session_id"] == self._selected_session_id), None)
        if prof is None:
            return

        long_sessions = self.repo.get_longitudinal_history_for_patient(prof["patient_id"])
        chosen_exercises = self._get_currently_selected_exercises()
        if not chosen_exercises:
            dom = prof["dominant_pathology"]
            target_k = dom if dom in EXERCISE_CATALOG else INCIDENCE_BACK
            chosen_exercises = EXERCISE_CATALOG[target_k]

        os.makedirs(REPORTS_DIR, exist_ok=True)
        safe_name = "".join(
            ch if ch.isalnum() or ch in ("_", "-") else "_"
            for ch in prof["person_name"]
        ).strip("_")
        default_filename = f"Informe_Clinico_{safe_name}_{prof['session_id']}.pdf"

        save_path = filedialog.asksaveasfilename(
            title="Guardar Informe Clínico en PDF",
            initialdir=REPORTS_DIR,
            initialfile=default_filename,
            defaultextension=".pdf",
            filetypes=[("Documento PDF", "*.pdf")],
        )
        if not save_path:
            return

        ok, msg = ClinicalPDFReportGenerator.generate_patient_pdf(
            output_path=save_path,
            profile=prof,
            longitudinal_sessions=long_sessions,
            selected_exercises=chosen_exercises,
        )
        if ok:
            if messagebox.askyesno(
                "Informe PDF Generado",
                f"{msg}\n\n¿Desea abrir el documento PDF ahora?",
            ):
                try:
                    if os.name == "nt":
                        os.startfile(save_path)  # type: ignore[attr-defined]
                    elif sys.platform == "darwin":
                        subprocess.Popen(["open", save_path])
                    else:
                        subprocess.Popen(["xdg-open", save_path])
                except Exception:
                    pass
        else:
            messagebox.showerror("Error al Generar PDF", msg)

    def _on_save_person_clicked(self, silent: bool = False) -> None:
        if not self._selected_session_id:
            if not silent:
                messagebox.showwarning(
                    "Seleccione una Persona",
                    "Seleccione primero una sesión en la tabla izquierda.",
                )
            return

        new_name = self.entry_person_name.get()
        new_notes = self.txt_annotations.get("1.0", "end").strip()
        chosen_ids = ",".join(ex["id"] for ex in self._get_currently_selected_exercises())

        ok, msg = self.repo.update_person_record(
            session_id=self._selected_session_id,
            new_name=new_name,
            new_notes=new_notes,
            risk_profile=self.cmb_risk_profile.get(),
            eva_pre=int(round(self.slider_eva_pre.get())),
            eva_post=int(round(self.slider_eva_post.get())),
            prescribed_routine=chosen_ids,
        )
        if ok:
            self.lbl_save_feedback.configure(
                text="✔ Guardado en Excel", text_color=ClinicalTheme.SUCCESS
            )
            self._refresh_all_views(select_initial=False)
        else:
            self.lbl_save_feedback.configure(
                text="✖ Error al guardar", text_color=ClinicalTheme.DANGER
            )
            if not silent:
                messagebox.showerror("Error al Guardar", msg)
    def _on_delete_selected_session(self) -> None:
        selected_items = list(self.tree_sessions.selection())
        if not selected_items:
            messagebox.showwarning(
                "Sin selección",
                "Haz clic sobre una o varias sesiones en la tabla superior (usa Ctrl + Clic para elegir varias).",
            )
            return

        session_ids: List[str] = []
        for item_iid in selected_items:
            vals = self.tree_sessions.item(item_iid, "values")
            sid = str(vals[1]).strip() if (vals and len(vals) >= 2) else str(item_iid).strip()
            if sid and sid not in session_ids:
                session_ids.append(sid)

        resumen = ", ".join(session_ids)
        if not messagebox.askyesno(
            "Confirmar Eliminación",
            f"¿Deseas eliminar {len(session_ids)} sesión(es): {resumen} y sus incidencias?",
        ):
            return

        for sid in session_ids:
            self.repo.delete_session_by_id(sid)

        self._selected_session_id = None
        self._refresh_all_views(select_initial=True)
        messagebox.showinfo("Listo", f"Sesiones eliminadas: {resumen}")

    def _insert_clinical_template(self) -> None:
        if not self._selected_session_id:
            return
        profiles = self.repo.get_all_person_profiles()
        prof = next(
            (p for p in profiles if p["session_id"] == self._selected_session_id), None
        )
        if prof is None:
            return

        template = (
            f"[EVALUACIÓN FISIOTERAPÉUTICA SAGITAL — {prof['fecha']}]\n"
            f"• Paciente: {prof['person_name']} ({prof['patient_id']} / {prof['session_id']})\n"
            f"• Perfil de Riesgo: {self.cmb_risk_profile.get()} | EVA Dolor: {int(round(self.slider_eva_pre.get()))}/10 → {int(round(self.slider_eva_post.get()))}/10\n"
            f"• Patología Dominante: {prof['dominant_pathology']} "
            f"(Ángulo medio: {prof['mean_angle_deg']:.1f}°, Máx: {prof['max_angle_deg']:.1f}°)\n"
            f"• Índice de Higiene Postural: {prof['hygiene_score_pct']:.1f}% "
            f"({prof['event_count']} incidencias en {format_seconds_human(prof['effective_monitored_sec'])})\n"
            f"• S (Subjetivo / Síntomas): \n"
            f"• O (Objetivo / Hallazgos Sagitales): \n"
            f"• A (Análisis Biomecánico): \n"
            f"• P (Plan Terapéutico y Pausas Activas): "
        )
        existing = self.txt_annotations.get("1.0", "end").strip()
        if existing:
            self.txt_annotations.insert("end", "\n\n" + template)
        else:
            self.txt_annotations.insert("1.0", template)

    def _append_protocol_to_active_patient(self, pathology_name: str) -> None:
        if not self._selected_session_id:
            messagebox.showinfo(
                "Seleccione un Paciente",
                "Seleccione primero una persona en la Pestaña 1.",
            )
            return

        # Marcar también automáticamente sus ejercicios asociados
        for ex in EXERCISE_CATALOG.get(pathology_name, []):
            if ex["id"] in self._exercise_vars:
                self._exercise_vars[ex["id"]].set(True)

        protocol_text = CLINICAL_KNOWLEDGE_BASE[pathology_name][
            "protocolo_fisioterapeutico"
        ]
        existing = self.txt_annotations.get("1.0", "end").strip()
        combined = f"{existing}\n\n{protocol_text}".strip() if existing else protocol_text

        self.txt_annotations.delete("1.0", "end")
        self.txt_annotations.insert("1.0", combined)
        self._on_save_person_clicked(silent=True)
        self._switch_tab("pacientes")
        self.lbl_save_feedback.configure(
            text=f"✔ Protocolo de {pathology_name} anexado",
            text_color=ClinicalTheme.SUCCESS,
        )

    def _on_create_manual_person(self) -> None:
        dialog = ctk.CTkInputDialog(
            text="Ingrese el Nombre Completo del nuevo Paciente / Persona:",
            title="Crear Nueva Ficha de Persona",
        )
        name_in = dialog.get_input()
        if name_in is None:
            return
        ok, msg, new_sid = self.repo.create_manual_patient_session(name_in)
        if ok:
            self._selected_session_id = new_sid
            self._refresh_all_views(select_initial=False)
            self.lbl_save_feedback.configure(
                text=f"✔ Creado {new_sid}", text_color=ClinicalTheme.SUCCESS
            )
        else:
            messagebox.showerror("Error", msg)

    # =========================================================================
    # RENDERIZADO DE LAS 4 GRÁFICAS COMPARATIVAS DE TODAS LAS PERSONAS (VISTA 2)
    # =========================================================================

    def _render_comparative_charts(self) -> None:
        summary = self.repo.get_cohort_summary()
        profiles = summary["profiles"]

        v_p, s_p = self.cohort_kpi_labels["personas"]
        v_p.configure(text=f"{summary['unique_patients']} Pacientes / {summary['total_people']} Ses.")
        s_p.configure(
            text=f"Tiempo monitoreado total: {format_seconds_human(summary['total_monitored_sec'])}"
        )

        v_i, s_i = self.cohort_kpi_labels["incidencias"]
        v_i.configure(text=f"{summary['total_events']} Incidencias")
        s_i.configure(
            text=f"Tiempo acumulado en anomalía: {format_seconds_human(summary['total_bad_sec'])}"
        )

        v_pat, s_pat = self.cohort_kpi_labels["patologia"]
        top_p = summary["most_frequent_pathology"]
        v_pat.configure(text=top_p)
        if top_p in summary["pathology_totals"]:
            pt = summary["pathology_totals"][top_p]
            s_pat.configure(
                text=f"{pt['count']} eventos ({pt['freq_pct']:.1f}% del total) | Media {pt['avg_angle']:.1f}°"
            )
        else:
            s_pat.configure(text="Sin eventos registrados")

        v_h, s_h = self.cohort_kpi_labels["higiene"]
        v_h.configure(text=f"{summary['avg_hygiene_pct']:.1f}%")
        sevs = summary["severity_totals"]
        s_h.configure(
            text=f"Leves: {sevs[SEVERITY_MILD]} | Moderadas: {sevs[SEVERITY_MODERATE]} | Críticas: {sevs[SEVERITY_CRITICAL]}"
        )

        self.cohort_fig.clear()
        if not profiles:
            ax = self.cohort_fig.add_subplot(1, 1, 1)
            ax.text(
                0.5,
                0.5,
                "No hay sesiones registradas aún en registro_higiene_postural.xlsx",
                ha="center",
                va="center",
                fontsize=12,
                color="#64748B",
            )
            ax.set_axis_off()
            self.cohort_canvas.draw_idle()
            return

        ax1 = self.cohort_fig.add_subplot(2, 2, 1)
        ax2 = self.cohort_fig.add_subplot(2, 2, 2)
        ax3 = self.cohort_fig.add_subplot(2, 2, 3)
        ax4 = self.cohort_fig.add_subplot(2, 2, 4)

        labels = [
            f"{p['person_name'][:15]}\n({p['session_id']})" for p in profiles
        ]
        x = np.arange(len(profiles))

        width = 0.25
        for idx, inc_name in enumerate(ALL_INCIDENCES):
            vals = [p["by_type"][inc_name]["count"] for p in profiles]
            offset = (idx - 1) * width
            bars = ax1.bar(
                x + offset,
                vals,
                width=width,
                label=inc_name,
                color=ClinicalTheme.CHART_COLORS[inc_name],
                edgecolor="#1E293B",
                linewidth=0.5,
            )
            for b in bars:
                h = b.get_height()
                if h > 0:
                    ax1.text(
                        b.get_x() + b.get_width() / 2.0,
                        h + 0.1,
                        f"{int(h)}",
                        ha="center",
                        va="bottom",
                        fontsize=7,
                        fontweight="bold",
                    )

        ax1.set_title(
            "1. Frecuencia de Incidencias por Persona y Patología",
            fontsize=10,
            fontweight="bold",
            color="#0F172A",
        )
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels, fontsize=8)
        ax1.set_ylabel("N° de Incidencias", fontsize=8)
        ax1.grid(axis="y", linestyle="--", alpha=0.35)
        ax1.legend(fontsize=7, loc="upper right")

        mean_angles = [p["mean_angle_deg"] for p in profiles]
        max_angles = [p["max_angle_deg"] for p in profiles]
        w2 = 0.34
        b_mean = ax2.bar(
            x - w2 / 2,
            mean_angles,
            width=w2,
            label="Ángulo Promedio (°)",
            color="#0284C7",
            edgecolor="#1E293B",
            linewidth=0.5,
        )
        b_max = ax2.bar(
            x + w2 / 2,
            max_angles,
            width=w2,
            label="Ángulo Pico Máximo (°)",
            color="#F97316",
            edgecolor="#1E293B",
            linewidth=0.5,
        )
        ax2.axhline(
            15.0,
            color="#DC2626",
            linestyle="--",
            linewidth=1.1,
            label="Umbral Clínico (15°)",
        )
        for b in (*b_mean, *b_max):
            h = b.get_height()
            if h > 0:
                ax2.text(
                    b.get_x() + b.get_width() / 2.0,
                    h + 0.3,
                    f"{h:.1f}°",
                    ha="center",
                    va="bottom",
                    fontsize=7,
                )
        ax2.set_title(
            "2. Ángulos Biomecánicos Detectados por Persona (°)",
            fontsize=10,
            fontweight="bold",
            color="#0F172A",
        )
        ax2.set_xticks(x)
        ax2.set_xticklabels(labels, fontsize=8)
        ax2.set_ylabel("Grados Sagitales (°)", fontsize=8)
        ax2.set_ylim(0, max(max(max_angles, default=20.0) * 1.25, 22.0))
        ax2.grid(axis="y", linestyle="--", alpha=0.35)
        ax2.legend(fontsize=7, loc="upper right")

        hygiene_vals = [p["hygiene_score_pct"] for p in profiles]
        bar_colors = [
            "#16A34A" if v >= 75.0 else ("#D97706" if v >= 50.0 else "#DC2626")
            for v in hygiene_vals
        ]
        bars_h = ax3.bar(
            x,
            hygiene_vals,
            width=0.48,
            color=bar_colors,
            edgecolor="#1E293B",
            linewidth=0.6,
        )
        for b, p in zip(bars_h, profiles):
            h = b.get_height()
            ax3.text(
                b.get_x() + b.get_width() / 2.0,
                min(96.0, h + 2.0),
                f"{h:.1f}%\n({p['bad_posture_sec']:.0f}s mal)",
                ha="center",
                va="bottom",
                fontsize=7,
                fontweight="bold",
            )
        ax3.set_title(
            "3. Ranking de Higiene Postural (%) por Persona",
            fontsize=10,
            fontweight="bold",
            color="#0F172A",
        )
        ax3.set_xticks(x)
        ax3.set_xticklabels(labels, fontsize=8)
        ax3.set_ylabel("% Cumplimiento Ergonómico", fontsize=8)
        ax3.set_ylim(0, 115)
        ax3.grid(axis="y", linestyle="--", alpha=0.35)

        mild_v = np.array([p["severities"][SEVERITY_MILD] for p in profiles])
        mod_v = np.array([p["severities"][SEVERITY_MODERATE] for p in profiles])
        crit_v = np.array([p["severities"][SEVERITY_CRITICAL] for p in profiles])

        ax4.bar(
            x,
            mild_v,
            width=0.48,
            label="Severidad Leve",
            color=ClinicalTheme.SEVERITY_COLORS[SEVERITY_MILD],
        )
        ax4.bar(
            x,
            mod_v,
            width=0.48,
            bottom=mild_v,
            label="Severidad Moderada",
            color=ClinicalTheme.SEVERITY_COLORS[SEVERITY_MODERATE],
        )
        ax4.bar(
            x,
            crit_v,
            width=0.48,
            bottom=mild_v + mod_v,
            label="Severidad Crítica",
            color=ClinicalTheme.SEVERITY_COLORS[SEVERITY_CRITICAL],
        )
        ax4.set_title(
            "4. Distribución de Severidades Clínicas por Persona",
            fontsize=10,
            fontweight="bold",
            color="#0F172A",
        )
        ax4.set_xticks(x)
        ax4.set_xticklabels(labels, fontsize=8)
        ax4.set_ylabel("N° de Eventos por Severidad", fontsize=8)
        ax4.grid(axis="y", linestyle="--", alpha=0.35)
        ax4.legend(fontsize=7, loc="upper right")

        self.cohort_fig.tight_layout(pad=1.6)
        self.cohort_canvas.draw_idle()

    # =========================================================================
    # POBLADO DEL HISTORIAL MAESTRO CONSOLIDADO (VISTA 4) Y UTILIDADES
    # =========================================================================

    def _populate_master_history_table(self) -> None:
        for item in self.tree_master.get_children():
            self.tree_master.delete(item)

        profiles = self.repo.get_all_person_profiles()
        name_map = {p["session_id"]: p["person_name"] for p in profiles}

        df = self.repo.incidences_df.copy()
        if df.empty:
            self.lbl_master_count.configure(text="0 registros")
            return

        person_sel = self.cmb_master_person.get()
        if person_sel and person_sel != "Todas las personas" and "|" in person_sel:
            target_sid = person_sel.split("|")[0].strip()
            df = df[df["ID_Sesion"] == target_sid]

        type_sel = self.cmb_master_type.get()
        if type_sel and type_sel != "Todas":
            df = df[df["Tipo_Incidencia"] == type_sel]

        sev_sel = self.cmb_master_sev.get()
        if sev_sel and sev_sel != "Todas":
            df = df[df["Severidad"] == sev_sel]

        df = df.iloc[::-1].reset_index(drop=True)
        self.lbl_master_count.configure(text=f"{len(df)} registros mostrados")

        for _, row in df.iterrows():
            sid = str(row["ID_Sesion"])
            pname = name_map.get(sid, sid or "Sin sesión")
            sev_str = str(row["Severidad"])
            self.tree_master.insert(
                "",
                "end",
                values=(
                    str(row["ID_Evento"]),
                    sid,
                    pname,
                    str(row["Fecha"]),
                    str(row["Hora"]),
                    str(row["Tipo_Incidencia"]),
                    f"{float(row['Angulo_Detectado']):.2f}°",
                    f"{float(row['Umbral_Limite']):.1f}°",
                    f"{float(row['Duracion_Segundos']):.2f} s",
                    sev_str,
                ),
                tags=(sev_str,) if sev_str in ALL_SEVERITIES else (),
            )

    def _manual_sync(self) -> None:
        self.repo.load_and_synchronize(persist_enrichment=True)
        self._refresh_all_views(select_initial=False)
        self.lbl_save_feedback.configure(
            text="✔ Sincronizado con Excel", text_color=ClinicalTheme.TEAL
        )

    def _auto_sync_loop(self) -> None:
        if self.repo.check_external_changes_and_reload():
            self._refresh_all_views(select_initial=False)
        self.after(3000, self._auto_sync_loop)

    def _launch_capture_app(self) -> None:
        if not os.path.exists(CAPTURE_APP_PATH):
            messagebox.showerror(
                "Archivo no encontrado",
                f"No se encontró la app de captura en:\n{CAPTURE_APP_PATH}",
            )
            return
        try:
            subprocess.Popen([sys.executable, CAPTURE_APP_PATH], cwd=BASE_DIR)
        except Exception as exc:
            messagebox.showerror("Error al lanzar App de Captura", str(exc))

    def _open_excel_external(self) -> None:
        if not os.path.exists(EXCEL_FILEPATH):
            return
        try:
            if os.name == "nt":
                os.startfile(EXCEL_FILEPATH)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", EXCEL_FILEPATH])
            else:
                subprocess.Popen(["xdg-open", EXCEL_FILEPATH])
        except Exception as exc:
            messagebox.showerror("Error al abrir Excel", str(exc))


def main() -> None:
    repo = ClinicalExcelRepository(EXCEL_FILEPATH)
    app = PhysioMotherAppGUI(repo)
    app.mainloop()


if __name__ == "__main__":
    main()
