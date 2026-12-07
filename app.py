from __future__ import annotations

import copy
import json
import os
import re
import time
import zipfile
from datetime import date
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse
from xml.etree import ElementTree as ET

from docx import Document
from docx.shared import Cm


ROOT = Path(__file__).resolve().parent
STATIC = ROOT / "static"
TEMPLATES = ROOT / "plantillas"
GENERATED = ROOT / "generadas"
DATA = ROOT / "datos"
QUESTIONS = ROOT / "preguntas.json"
EQUIPMENT = ROOT / "equipos.json"
ASSETS = ROOT / "assets"

for folder in (TEMPLATES, GENERATED, DATA, ASSETS):
    folder.mkdir(parents=True, exist_ok=True)

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
TEXT_TAG = f"{{{WORD_NS}}}t"
RUN_TAG = f"{{{WORD_NS}}}r"
BR_TAG = f"{{{WORD_NS}}}br"
PARA_TAG = f"{{{WORD_NS}}}p"
PART_RE = re.compile(r"^word/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$")
PH_RE = re.compile(r"\{\{\s*(.*?)\s*\}\}")
COND_RE = re.compile(r"\{%p\s+(if\s+(.+?)|else|endif)\s*%\}")
LOOSE_COND_RE = re.compile(r"\{%p\s+(if\s+(.+?)|else|endif)\s*\}")
INLINE_COND_RE = re.compile(r"\{%p\s+if\s+(.+?)\s*%\}(.*?)(?:\{%p\s+else\s*%\}(.*?))?\{%p\s+endif\s*%\}")
FALSE_PLACEHOLDERS = {"1.1", "1.2", "1.3", "2.1", "1+\uf061 (T-20)", "(Tmax-T0) (I/Imax)²"}
MONTHS = {
    1: "enero",
    2: "febrero",
    3: "marzo",
    4: "abril",
    5: "mayo",
    6: "junio",
    7: "julio",
    8: "agosto",
    9: "septiembre",
    10: "octubre",
    11: "noviembre",
    12: "diciembre",
}


def text_of(paragraph: ET.Element) -> str:
    return "".join((node.text or "") for node in paragraph.iter(TEXT_TAG))


def set_paragraph_text(paragraph: ET.Element, value: str) -> None:
    nodes = list(paragraph.iter(TEXT_TAG))
    if not nodes:
        return
    nodes[0].text = value
    for node in nodes[1:]:
        node.text = ""


def parent_map(root: ET.Element) -> dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in parent}


def remove_paragraph(paragraph: ET.Element, parents: dict[ET.Element, ET.Element]) -> None:
    parent = parents.get(paragraph)
    if parent is not None:
        parent.remove(paragraph)


def condition_flags(answers: dict) -> dict[str, bool]:
    _, total_w = luminaires(answers)
    return {
        "Lleva_pararrayos": answers.get("lleva_pararrayos") == "SI",
        "Lleva_Bateria_Condensadores": answers.get("lleva_bateria") == "SI",
        "Lleva_Bote_fijo": answers.get("lleva_bote_fijo") == "SI" and answers.get("tipo_suministro") == "MT",
        "media_tension": answers.get("tipo_suministro") == "MT",
        "MT": answers.get("tipo_suministro") == "MT",
        "lleva_vehículo_electrico": answers.get("lleva_rve") == "SI",
        "Lleva_Fotovoltaica": answers.get("lleva_fv") == "SI",
        "lleva_fotovoltaica": answers.get("lleva_fv") == "SI",
        "Lleva_fotovoltaica": answers.get("lleva_fv") == "SI",
        "FV es SI": answers.get("lleva_fv") == "SI",
        "Cubierta": answers.get("ubicacion_fv") == "Cubierta",
        "AlumbExt > 1000": answers.get("lleva_alumbrado") == "SI" and total_w > 1000,
    }


def clean_value(value) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        stripped = value.strip()
        if stripped in {"-", "—"}:
            return "NO APLICA"
        return stripped
    return str(value)


def get_answer(answers: dict, key: str, default: str = "") -> str:
    return clean_value(answers.get(key, default))


def as_float(value: str) -> float | None:
    value = clean_value(value).replace(",", ".")
    match = re.search(r"-?\d+(\.\d+)?", value)
    if not match:
        return None
    return float(match.group(0))


def format_decimal(value: float, decimals: int = 2) -> str:
    txt = f"{value:.{decimals}f}"
    if "." in txt:
        txt = txt.rstrip("0").rstrip(".")
    return txt.replace(".", ",")


def installation_type(answers: dict) -> str:
    tipo = get_answer(answers, "tipo_instalacion", "instalación")
    if tipo == "OTRA":
        return get_answer(answers, "tipo_instalacion_otro", "instalación")
    return tipo


def technical_object(answers: dict) -> str:
    tipo = installation_type(answers)
    nombre = get_answer(answers, "nombre_corto", tipo)
    borrador = get_answer(answers, "objeto_proyecto")
    if not borrador:
        return "PENDIENTE"
    if tipo == "EBAR":
        return (
            f"El objeto del presente proyecto es definir y justificar la instalación eléctrica de baja tensión "
            f"necesaria para el suministro eléctrico de la {nombre}, destinada al bombeo de aguas residuales "
            f"hasta la estación depuradora para su tratamiento y posterior vertido en condiciones óptimas."
        )
    if tipo == "EDAR":
        return (
            f"El objeto del presente proyecto es definir y justificar la instalación eléctrica de baja tensión "
            f"necesaria para el suministro eléctrico de la {nombre}, destinada a la depuración de aguas "
            f"residuales para su vertido en condiciones óptimas."
        )
    uso = get_answer(answers, "uso_tecnico_otro")
    if uso:
        return f"El objeto del presente proyecto es definir y justificar la instalación eléctrica necesaria para el suministro de {nombre}, destinada a {uso}."
    return f"El objeto del presente proyecto es definir y justificar la instalación eléctrica necesaria para el suministro de {nombre}."


def technical_use(answers: dict) -> str:
    tipo = get_answer(answers, "tipo_instalacion")
    if tipo == "EBAR":
        return "uso principal es el bombeo de aguas residuales hasta la estación depuradora para su tratamiento y posterior vertido en condiciones adecuadas"
    if tipo == "EDAR":
        return "uso principal es la depuración de aguas residuales para su vertido en condiciones adecuadas"
    if tipo == "INDUSTRIA":
        return "uso principal es el desarrollo de la actividad industrial prevista, con alimentación eléctrica a los equipos de proceso, servicios auxiliares y sistemas de control asociados"
    uso = get_answer(answers, "uso_tecnico_otro")
    if uso:
        return f"uso principal es {uso}"
    return "uso principal queda pendiente de definición técnica"


def technical_background(answers: dict) -> str:
    raw = get_answer(answers, "antecedentes")
    tipo = installation_type(answers)
    nombre = get_answer(answers, "nombre_corto", tipo)
    municipio = get_answer(answers, "municipio_obra")
    suministro = get_answer(answers, "tipo_suministro", "BT")
    if raw and raw.lower() not in {"hazlos tú", "hazlos tu", "hazlo tú", "hazlo tu"}:
        return raw
    if tipo == "EBAR":
        return (
            f"La presente actuación se plantea con el fin de dotar a la {nombre}, situada en el término municipal "
            f"de {municipio}, de una instalación eléctrica adecuada para el servicio previsto. La estación tiene "
            f"como función principal el bombeo de aguas residuales hasta la estación depuradora correspondiente, "
            f"por lo que resulta necesario disponer de una alimentación eléctrica fiable, segura y correctamente "
            f"dimensionada para los equipos electromecánicos, sistemas de control y servicios auxiliares asociados. "
            f"El suministro se proyecta en {suministro}, conforme al Reglamento Electrotécnico para Baja Tensión, "
            f"sus Instrucciones Técnicas Complementarias y la normativa técnica que resulte de aplicación."
        )
    if tipo == "EDAR":
        return (
            f"La presente actuación se plantea con el fin de dotar a la {nombre}, situada en el término municipal "
            f"de {municipio}, de una instalación eléctrica adecuada para el proceso de depuración de aguas residuales. "
            f"La instalación se diseña para alimentar de forma segura y reglamentaria los equipos de proceso, control, "
            f"alumbrado y servicios auxiliares de la planta, conforme al Reglamento Electrotécnico para Baja Tensión "
            f"y sus Instrucciones Técnicas Complementarias."
        )
    uso = get_answer(answers, "uso_tecnico_otro")
    if uso:
        return (
            f"La presente actuación se plantea con el fin de dotar a {nombre}, situada en el término municipal "
            f"de {municipio}, de una instalación eléctrica segura, reglamentaria y adecuada para {uso}. "
            f"La solución se proyecta en {suministro}, conforme al Reglamento Electrotécnico para Baja Tensión "
            f"y demás normativa técnica aplicable."
        )
    return (
        f"La presente actuación se plantea con el fin de dotar al establecimiento industrial {nombre} de una "
        f"instalación eléctrica segura, reglamentaria y adecuada a las condiciones de servicio previstas. "
        f"La solución se proyecta conforme al Reglamento Electrotécnico para Baja Tensión y demás normativa "
        f"técnica aplicable."
    )


def origin_text(answers: dict) -> str:
    tipo = get_answer(answers, "tipo_suministro", "BT")
    raw = get_answer(answers, "origen_instalacion")
    if tipo == "BT":
        return (
            "desde la red de baja tensión de la compañía suministradora, a través de un armario de medida de "
            "Baja Tensión situado en las proximidades de la planta. La medida del consumo se realizará en Baja Tensión."
        )
    return raw or "desde el centro de transformación interior propiedad del titular, con medida en Alta Tensión."


def supply_description(answers: dict) -> str:
    tipo = get_answer(answers, "tipo_suministro", "BT")
    if tipo == "BT":
        return (
            "El suministro eléctrico se realizará en baja tensión desde la red de la compañía suministradora, "
            "mediante armario de medida, a una tensión nominal de 400/230 V en corriente alterna."
        )
    return get_answer(answers, "origen_instalacion") or "PENDIENTE"


def format_cgbt_boards(value: str) -> str:
    raw = clean_value(value)
    if not raw:
        return "PENDIENTE"
    if raw == "NO APLICA":
        return raw
    if "\n" in raw:
        items = [item.strip(" -\t") for item in raw.splitlines() if item.strip(" -\t")]
    else:
        items = [item.strip(" -\t") for item in re.split(r"\s*(?:,|;|\sy\s)\s*", raw) if item.strip(" -\t")]
    return "\n".join(items) if items else raw


def si_no_detail(answers: dict, key: str, positive: str, negative: str) -> str:
    data = answers.get(key, {})
    if isinstance(data, dict) and data.get("value") == "SI":
        detail = clean_value(data.get("detail"))
        return detail if detail else "Sí"
    return negative


def battery_characteristics(answers: dict) -> str:
    marca = get_answer(answers, "marca_bateria")
    modelo = get_answer(answers, "modelo_bateria")
    potencia = get_answer(answers, "potencia_bateria")
    escalones = get_answer(answers, "escalones_bateria")
    if marca.lower() == "circutor" and "optim 3 p&p-12" in modelo.lower():
        return (
            "Batería automática de condensadores Circutor OPTIM 3 P&P-12,5-440, código R3L110, para compensación "
            "automática de energía reactiva mediante maniobra por contactores. Equipo de 3 pasos, composición "
            "2,5+5+5 kvar, potencia nominal 12,5 kvar a 440 V y 10 kvar a 400 V, tensión de uso 440 V, sección "
            "de cable recomendada 6 mm², fijación mural e interruptor automático incluido."
        )
    bits = [f"batería automática de condensadores {marca} {modelo}".strip()]
    if potencia:
        bits.append(f"potencia {potencia} kvar")
    if escalones:
        bits.append(f"escalones {escalones}")
    return ", ".join(bits) + "."


def equipment_slug(*parts: str) -> str:
    raw = "_".join(clean_value(part).lower() for part in parts if clean_value(part))
    raw = re.sub(r"[^a-z0-9áéíóúüñ]+", "_", raw, flags=re.IGNORECASE).strip("_")
    return raw or "equipo"


def load_equipment_db() -> list[dict]:
    if not EQUIPMENT.exists():
        return []
    try:
        data = json.loads(EQUIPMENT.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return []
    return data.get("equipos", []) if isinstance(data, dict) else []


def find_equipment(category: str, marca: str, modelo: str) -> dict | None:
    marca_norm = clean_value(marca).lower()
    modelo_norm = clean_value(modelo).lower()
    for item in load_equipment_db():
        if clean_value(item.get("categoria")).upper() != category.upper():
            continue
        if clean_value(item.get("marca")).lower() != marca_norm:
            continue
        item_model = clean_value(item.get("modelo")).lower()
        if item_model == modelo_norm or item_model in modelo_norm or modelo_norm in item_model:
            return item
    return None


def generic_equipment_characteristics(category: str, marca: str, modelo: str, potencia: str = "") -> str:
    label = {
        "RVE": "Equipo de recarga de vehículo eléctrico",
        "FV_PANEL": "Módulo fotovoltaico",
        "FV_INVERTER": "Inversor fotovoltaico",
    }.get(category, "Equipo")
    base = f"{label} {marca} {modelo}".strip()
    if potencia:
        base += f", de potencia nominal {potencia}"
    if category == "RVE":
        return (
            f"{base}. Se deberán tomar de la ficha técnica del fabricante las características eléctricas "
            "principales: tensión de alimentación, intensidad máxima, potencia de salida, modo de carga, "
            "tipo de conector, protecciones integradas, comunicaciones, grado IP/IK y dimensiones."
        )
    if category == "FV_PANEL":
        return (
            f"{base}. Se deberán tomar de la ficha técnica del fabricante las características eléctricas "
            "principales: Pmax, Vmpp, Impp, Voc, Isc, coeficientes de temperatura, tensión máxima del sistema, "
            "eficiencia, dimensiones y peso."
        )
    if category == "FV_INVERTER":
        return (
            f"{base}. Se deberán tomar de la ficha técnica del fabricante las características eléctricas "
            "principales: potencia nominal AC, potencia máxima DC, tensión máxima DC, rango MPPT, número de "
            "MPPT, intensidad máxima por entrada, rendimiento, protecciones, comunicaciones, grado IP y dimensiones."
        )
    return f"{base}. Características pendientes de completar según ficha técnica del fabricante."


def equipment_characteristics(category: str, marca: str, modelo: str, potencia: str = "") -> str:
    item = find_equipment(category, marca, modelo)
    if item and clean_value(item.get("caracteristicas")):
        return clean_value(item.get("caracteristicas"))
    return generic_equipment_characteristics(category, marca, modelo, potencia)


def equipment_image(category: str, marca: str, modelo: str) -> Path | None:
    item = find_equipment(category, marca, modelo)
    if item:
        filename = clean_value(item.get("imagen"))
        if filename:
            path = ASSETS / filename
            if path.exists():
                return path
    for ext in (".png", ".jpg", ".jpeg"):
        path = ASSETS / f"{equipment_slug(category, marca, modelo)}{ext}"
        if path.exists():
            return path
    return None


def rve_characteristics(answers: dict) -> str:
    return equipment_characteristics(
        "RVE",
        get_answer(answers, "marca_rve"),
        get_answer(answers, "modelo_rve"),
        suffix(get_answer(answers, "potencia_rve"), " kW"),
    )


def fv_instalation_summary(answers: dict) -> str:
    if answers.get("lleva_fv") != "SI":
        return "NO APLICA"
    location = get_answer(answers, "ubicacion_fv", "PENDIENTE")
    building = get_answer(answers, "edificio_fv", "PENDIENTE")
    panels = get_answer(answers, "numero_paneles_fv", "PENDIENTE")
    panel_power = get_answer(answers, "potencia_panel_fv", "PENDIENTE")
    inverters = get_answer(answers, "numero_inversores_fv", "PENDIENTE")
    inverter_power = get_answer(answers, "potencia_inversores_fv", "PENDIENTE")
    return (
        f"Se proyecta una instalación fotovoltaica sobre {location.lower()}, en {building}, "
        f"compuesta por {panels} módulos de {panel_power} e inversores "
        f"({inverters} unidad/es, {inverter_power})."
    )


def fv_peak_power(answers: dict) -> str:
    panels = as_float(get_answer(answers, "numero_paneles_fv"))
    panel_power = as_float(get_answer(answers, "potencia_panel_fv"))
    if panels is None or panel_power is None:
        return "PENDIENTE"
    return format_decimal((panels * panel_power) / 1000)


def string_detail(answers: dict, index: int) -> str:
    raw = get_answer(answers, "placas_por_string_fv")
    if not raw:
        return "PENDIENTE"
    parts = [part.strip(" -\t") for part in re.split(r"\n|;", raw) if part.strip(" -\t")]
    if len(parts) > index:
        return parts[index]
    if index == 0:
        return raw
    return "-"


def panel_characteristics(answers: dict) -> str:
    return equipment_characteristics(
        "FV_PANEL",
        get_answer(answers, "marca_placa"),
        get_answer(answers, "modelo_placa"),
        suffix(get_answer(answers, "potencia_panel_fv"), " Wp"),
    )


def inverter_characteristics(answers: dict) -> str:
    return equipment_characteristics(
        "FV_INVERTER",
        get_answer(answers, "marca_inversor"),
        get_answer(answers, "modelo_inversor"),
        get_answer(answers, "potencia_inversores_fv"),
    )


def luminaires(answers: dict) -> tuple[list[dict], float]:
    rows = answers.get("luminarias") or []
    if not isinstance(rows, list):
        return [], 0
    total = 0.0
    clean_rows = []
    for row in rows:
        if not isinstance(row, dict):
            continue
        tipo = clean_value(row.get("tipo"))
        cantidad = as_float(clean_value(row.get("cantidad"))) or 0
        potencia = as_float(clean_value(row.get("potencia"))) or 0
        if not tipo and not cantidad and not potencia:
            continue
        total += cantidad * potencia
        clean_rows.append({"tipo": tipo, "cantidad": cantidad, "potencia": potencia})
    return clean_rows, total


def build_values(answers: dict) -> dict[str, str]:
    rows, total_w = luminaires(answers)
    up, imax = split_up_imax(get_answer(answers, "descargador_cgbt"))
    today = date.today()
    tipo = get_answer(answers, "tipo_instalacion")
    tipo_real = installation_type(answers)
    nombre = get_answer(answers, "nombre_corto", tipo)
    tipo_phrase = "industria" if tipo == "INDUSTRIA" else tipo_real
    values = {
        "TÍTULO DEL PROYECTO": get_answer(answers, "titulo_proyecto"),
        "Nº EXPEDIENTE": get_answer(answers, "expediente"),
        "TITULAR": get_answer(answers, "titular"),
        "Titular": get_answer(answers, "titular"),
        "CIF TITULAR": get_answer(answers, "cif_titular"),
        "DOMICILIO TITULAR": get_answer(answers, "domicilio_titular"),
        "Domicilio titular": get_answer(answers, "domicilio_titular"),
        "POBLACIÓN TITULAR": get_answer(answers, "poblacion_titular"),
        "Población titular": get_answer(answers, "poblacion_titular"),
        "PROVINCIA TITULAR": get_answer(answers, "provincia_titular"),
        "Provincia titular": get_answer(answers, "provincia_titular"),
        "CP TITULAR": get_answer(answers, "cp_titular"),
        "DIRECCION OBRA": get_answer(answers, "direccion_obra"),
        "DIRECCIÓN OBRA": get_answer(answers, "direccion_obra"),
        "MUNICIPIO OBRA": get_answer(answers, "municipio_obra"),
        "Municipio obra": get_answer(answers, "municipio_obra"),
        "MUNICIPIO": get_answer(answers, "municipio_obra"),
        "Municipio": get_answer(answers, "municipio_obra"),
        "PROVINCIA OBRA": get_answer(answers, "provincia_obra"),
        "PROVINCIA OBRA ": get_answer(answers, "provincia_obra"),
        "Provincia obra": get_answer(answers, "provincia_obra"),
        "Provincia": get_answer(answers, "provincia_obra"),
        "CP OBRA": get_answer(answers, "cp_obra"),
        "CP Obra": get_answer(answers, "cp_obra"),
        "nº polígono": "no consta",
        "nº parcela": "no consta",
        "PENDIENTE DE DEFINIR EDAR-EBAR-INDUSTRIA": tipo_phrase,
        "PENDIENTE DE DEFINIR": nombre,
        "uso principal": technical_use(answers),
        "OBJETO DEL PROYECTO": technical_object(answers),
        "PENDIENTE DE DEFINICIÓN ANTECEDENTES / MOTIVACION": technical_background(answers),
        "COMPAÑÍA SUMINISTRADORA": get_answer(answers, "compania"),
        "Tipo de Suministro MT/BT": get_answer(answers, "tipo_suministro"),
        "MT/BT": get_answer(answers, "tipo_suministro"),
        "PENDIENTE DE INDICAR SI EL SUMINISTRO ES EN BAJA TENSIÓN (BT) O EN MEDIA TENSIÓN (MT) CON CENTRO DE TRANSFORMACIÓN PROPIO, Y LAS CARACTERÍSTICAS CORRESPONDIENTES": supply_description(answers),
        "ORIGEN INSTALACION MT/BT": origin_text(answers),
        "Sección DI": get_answer(answers, "seccion_di"),
        "Cuadro eléctricos conectados al CGBT": format_cgbt_boards(get_answer(answers, "cuadros_cgbt")),
        "Cuadro eléctricos conectados al CGBT (numerar tantos como haya)": format_cgbt_boards(get_answer(answers, "cuadros_cgbt")),
        "Cuadros conectados al CGBT": format_cgbt_boards(get_answer(answers, "cuadros_cgbt")),
        "Tipo de local seco": si_no_detail(answers, "local_seco", "local seco", "No se prevén locales secos específicos."),
        "Tipo de local humedo": si_no_detail(answers, "local_humedo", "local húmedo", "No se prevén locales húmedos."),
        "Tipo de local mojado": si_no_detail(answers, "local_mojado", "local mojado", "No se prevén locales mojados."),
        "Tipo de local explosion": si_no_detail(answers, "local_explosion", "local con riesgo de incendio o explosión", "-"),
        "Categoría": get_answer(answers, "categoria_descargador", "Categoría I"),
        "Categoría del descargador de sobretensiones del CGBT": get_answer(answers, "categoria_descargador", "Categoría I"),
        "Descargador de sobretensiones CGBT- Up e Imax": get_answer(answers, "descargador_cgbt"),
        "Up": up,
        "Imax": imax,
        "Descargador de sobretensiones CCM - Up e Imax": get_answer(answers, "descargador_ccm"),
        "Ud máx CGBT": suffix(get_answer(answers, "ud_cgbt"), " V"),
        "IΔ máx CGBT": suffix(get_answer(answers, "id_cgbt"), " A"),
        "Rt máx  CGBT": rt_value(answers, "rt_cgbt", "ud_cgbt", "id_cgbt"),
        "Rt máx CGBT": rt_value(answers, "rt_cgbt", "ud_cgbt", "id_cgbt"),
        "Ud máx CCMs": get_answer(answers, "ud_ccm"),
        "IΔ máx CCMs": get_answer(answers, "id_ccm"),
        "Rt máx CCMs": rt_value(answers, "rt_ccm", "ud_ccm", "id_ccm"),
        "Ud máx C. Secundarios": get_answer(answers, "ud_secundarios"),
        "IΔ máx C. Secundarios": get_answer(answers, "id_secundarios"),
        "Rt máx C. Secundarios": rt_value(answers, "rt_secundarios", "ud_secundarios", "id_secundarios"),
        "Metros cable cu": get_answer(answers, "metros_cable_cu"),
        "Nº de picas": get_answer(answers, "numero_picas"),
        "PENDIENTE DE DEFINICIÓN PARARRAYOS": "NO APLICA",
        "PENDIENTE DE DEFINICIÓN BATERIA CONDENSADORES": "Se prevé la instalación de batería automática de condensadores para compensación de energía reactiva." if answers.get("lleva_bateria") == "SI" else "NO APLICA",
        "potencia de la bateria": get_answer(answers, "potencia_bateria"),
        "escalones de la bateria": get_answer(answers, "escalones_bateria"),
        "escalones indicados": get_answer(answers, "escalones_bateria"),
        "marca de la bateria": get_answer(answers, "marca_bateria"),
        "modelo de la bateria": get_answer(answers, "modelo_bateria"),
        "caracteristicas de la bateria": battery_characteristics(answers) if answers.get("lleva_bateria") == "SI" else "NO APLICA",
        "imagen de la bateria": "",
        "PENDIENTE DE DEFINICIÓN BATERIA BOTE FIJO": "NO APLICA",
        "PENDIENTE DE DEFINICIÓN BOTE FIJO": "NO APLICA",
        "potencia bote": bote_power(answers),
        "marca del bote fijo": bote_fijo_value(answers, "marca_bote_fijo"),
        "modelo del bote fijo": bote_fijo_value(answers, "modelo_bote_fijo"),
        "caracteristicas del bote fijo": bote_fijo_value(answers, "caracteristicas_bote_fijo"),
        "imagen del bote fijo": "",
        "Tipo Luminaria 1": lum_value(rows, 0, "tipo"),
        "numero de luminarias 1": lum_value(rows, 0, "cantidad"),
        "Potencia Luminaria 1": suffix(lum_value(rows, 0, "potencia"), " W"),
        "Tipo Luminaria 2": lum_value(rows, 1, "tipo"),
        "numero de luminarias 2": lum_value(rows, 1, "cantidad"),
        "Potencia Luminaria 2": suffix(lum_value(rows, 1, "potencia"), " W"),
        "Tipo Luminaria 3": lum_value(rows, 2, "tipo"),
        "numero de luminarias 3": lum_value(rows, 2, "cantidad"),
        "Potencia Luminaria 3": suffix(lum_value(rows, 2, "potencia"), " W"),
        "potencia de cada tipo": luminaires_description(rows),
        "altura de las columnas": suffix(get_answer(answers, "altura_columnas"), " m"),
        "ubicacion del cuadro de control de alumbrado": get_answer(answers, "ubicacion_cuadro_alumbrado"),
        "monofosicos": "monofásicos" if answers.get("circuitos_alumbrado") == "monofásicos" else "",
        "trifasicos": "trifásicos" if answers.get("circuitos_alumbrado") == "trifásicos" else "",
        "si la Potencia Alumb. Ext > 1000": alumbrado_rule_text(answers, total_w),
        "end si la Potencia Alumb. Ext > 1000": "",
        "Marca equipo": get_answer(answers, "marca_rve"),
        "Modelo equipo": get_answer(answers, "modelo_rve"),
        "Potencia RVE": suffix(get_answer(answers, "potencia_rve"), " kW"),
        "Caracteristicas RVE": rve_characteristics(answers),
        "Características RVE": rve_characteristics(answers),
        "Aspecto cargador": "{{Aspecto cargador}}",
        "Lleva instalación Fotovoltaica": "SÍ" if answers.get("lleva_fv") == "SI" else "NO",
        "Suelo o Cubierta": get_answer(answers, "ubicacion_fv"),
        "Edificio FV": get_answer(answers, "edificio_fv"),
        "Numero paneles FV": get_answer(answers, "numero_paneles_fv"),
        "Número paneles FV": get_answer(answers, "numero_paneles_fv"),
        "Potencia paneles": suffix(get_answer(answers, "potencia_panel_fv"), " Wp"),
        "Marca placa": get_answer(answers, "marca_placa"),
        "Modelo placa": get_answer(answers, "modelo_placa"),
        "Numero strings": get_answer(answers, "numero_strings_fv"),
        "Número strings": get_answer(answers, "numero_strings_fv"),
        "Numero tipos strings": get_answer(answers, "numero_tipos_strings_fv"),
        "Número tipos strings": get_answer(answers, "numero_tipos_strings_fv"),
        "Placas por string": get_answer(answers, "placas_por_string_fv"),
        "Placas por string 1": string_detail(answers, 0),
        "Placas por string 2": string_detail(answers, 1),
        "Numero inversores": get_answer(answers, "numero_inversores_fv"),
        "Número inversores": get_answer(answers, "numero_inversores_fv"),
        "Potencia inversores": get_answer(answers, "potencia_inversores_fv"),
        "Marca inversor": get_answer(answers, "marca_inversor"),
        "Modelo inversor": get_answer(answers, "modelo_inversor"),
        "Resumen FV": fv_instalation_summary(answers),
        "Caracteristicas Placa": panel_characteristics(answers),
        "Características Placa": panel_characteristics(answers),
        "Aspecto Placa": "{{Aspecto Placa}}",
        "Caracteristicas inversor": inverter_characteristics(answers),
        "Características inversor": inverter_characteristics(answers),
        "Caracteristicas Inversor": inverter_characteristics(answers),
        "Características Inversor": inverter_characteristics(answers),
        "Aspecto inversor": "{{Aspecto inversor}}",
        "Aspecto Inversor": "{{Aspecto Inversor}}",
        "día de hoy": str(today.day),
        "mes": MONTHS[today.month],
        "año": str(today.year),
        "numero de transformadores": mt_value(answers, "numero_transformadores"),
        "Número de transformadores del CT": mt_value(answers, "numero_transformadores"),
        "potencia de transformadores": mt_value(answers, "potencia_transformadores"),
        "POTENCIA TOTAL CT": ct_total_power(answers),
        "POTENCIA TRANSFORMADOR CT": mt_value(answers, "potencia_transformadores"),
        "RELACIÓN DE TRANSFORMACIÓN": mt_value(answers, "relacion_transformacion"),
    }
    return values


def suffix(value: str, unit: str) -> str:
    value = clean_value(value)
    if not value or value == "NO APLICA" or unit.strip() in value:
        return value
    return f"{value}{unit}"


def mt_value(answers: dict, key: str, default: str = "PENDIENTE") -> str:
    if answers.get("tipo_suministro") != "MT":
        return "NO APLICA"
    return get_answer(answers, key, default)


def ct_total_power(answers: dict) -> str:
    if answers.get("tipo_suministro") != "MT":
        return "NO APLICA"
    explicit = get_answer(answers, "potencia_total_ct")
    if explicit and explicit != "PENDIENTE":
        return suffix(explicit, " kVA")
    number = as_float(get_answer(answers, "numero_transformadores"))
    unit_power = as_float(get_answer(answers, "potencia_transformadores"))
    if number is not None and unit_power is not None:
        return suffix(format_decimal(number * unit_power), " kVA")
    return explicit or "PENDIENTE"


def bote_fijo_value(answers: dict, key: str, default: str = "PENDIENTE") -> str:
    if answers.get("lleva_bote_fijo") != "SI" or answers.get("tipo_suministro") != "MT":
        return "NO APLICA"
    return get_answer(answers, key, default)


def bote_power(answers: dict) -> str:
    value = bote_fijo_value(answers, "potencia_bote", "")
    if value:
        numeric = as_float(value)
        return format_decimal(numeric) if numeric is not None else value
    total = as_float(ct_total_power(answers))
    if total is not None:
        return format_decimal(total * 0.05)
    return "PENDIENTE"


def split_up_imax(value: str) -> tuple[str, str]:
    parts = re.findall(r"\d+(?:[,.]\d+)?", clean_value(value))
    if len(parts) >= 2:
        return parts[0].replace(".", ","), parts[1].replace(".", ",")
    if len(parts) == 1:
        return parts[0].replace(".", ","), "PENDIENTE"
    return "PENDIENTE", "PENDIENTE"


def rt_value(answers: dict, rt_key: str, ud_key: str, delta_key: str) -> str:
    explicit = get_answer(answers, rt_key)
    if explicit == "NO APLICA":
        return explicit
    if explicit:
        return suffix(explicit.replace(".", ","), " Ω")
    ud = as_float(get_answer(answers, ud_key))
    delta = as_float(get_answer(answers, delta_key))
    if ud is not None and delta:
        return f"{format_decimal(ud / delta)} Ω"
    return "PENDIENTE"


def lum_value(rows: list[dict], index: int, key: str) -> str:
    if index >= len(rows):
        return "NO APLICA"
    value = rows[index].get(key, "")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).replace(".", ",")


def luminaires_description(rows: list[dict]) -> str:
    if not rows:
        return "NO APLICA"
    parts = []
    for row in rows:
        parts.append(f"{row['tipo']}: {lum_value([row], 0, 'cantidad')} luminarias de {lum_value([row], 0, 'potencia')} W")
    return "; ".join(parts)


def alumbrado_rule_text(answers: dict, total_w: float) -> str:
    if answers.get("lleva_alumbrado") != "SI":
        return "No se dispone de alumbrado exterior en la planta."
    if total_w <= 1000:
        return (
            f"La potencia instalada del alumbrado exterior asciende a {format_decimal(total_w / 1000)} kW, por lo que "
            "no se supera el límite de 1 kW y no resulta de aplicación el Reglamento de Eficiencia Energética de las "
            "Instalaciones de Alumbrado Exterior."
        )
    return (
        f"La potencia total instalada en el alumbrado exterior asciende a {format_decimal(total_w / 1000)} kW, "
        "por lo que resulta de aplicación el Reglamento de Eficiencia Energética en Instalaciones de Alumbrado Exterior."
    )


def normalize_multiline_inline_conditionals(root: ET.Element, answers: dict) -> None:
    is_cover = answers.get("ubicacion_fv") == "Cubierta"
    tipo = installation_type(answers)
    parents = parent_map(root)
    for para in list(root.iter(PARA_TAG)):
        text = text_of(para).strip()
        if text.startswith("En nuestro caso, se opta por un sistema:") and "{%p if Cubierta%}" in text:
            if is_cover:
                set_paragraph_text(para, f"En nuestro caso, se opta por un sistema fijado a cubierta de la planta de la {tipo}, del siguiente tipo:")
            else:
                set_paragraph_text(para, f"En nuestro caso, se opta por un sistema fijado al suelo de la planta de la {tipo}, del siguiente tipo:")
            parent = parents.get(para)
            if parent is None:
                continue
            siblings = list(parent)
            index = siblings.index(para)
            for sibling in siblings[index + 1 : index + 4]:
                sibling_text = text_of(sibling).strip() if sibling.tag == PARA_TAG else ""
                if sibling_text in {"{%p else %}", "{%p endif %}"} or sibling_text.startswith("{%p if Cubierta%} fijado al suelo"):
                    remove_paragraph(sibling, parents)


def apply_conditionals(root: ET.Element, answers: dict) -> None:
    parents = parent_map(root)
    paragraphs = list(root.iter(PARA_TAG))
    remove_ids: set[int] = set()
    stack: list[dict] = []
    flags = condition_flags(answers)
    for para in paragraphs:
        text = text_of(para).strip()
        marker = COND_RE.fullmatch(text) or LOOSE_COND_RE.fullmatch(text)
        if not marker:
            if stack and stack[-1]["remove"]:
                remove_ids.add(id(para))
            continue
        token = marker.group(1)
        remove_ids.add(id(para))
        if token.startswith("if "):
            condition = (marker.group(2) or "").strip()
            keep = flags.get(condition, False)
            stack.append({"keep": keep, "remove": not keep})
        elif token == "else" and stack:
            stack[-1]["remove"] = stack[-1]["keep"]
        elif token == "endif" and stack:
            stack.pop()
    for para in paragraphs:
        if "si la Potencia Alumb. Ext > 1000" in text_of(para) or "end si la Potencia Alumb. Ext > 1000" in text_of(para):
            remove_ids.add(id(para))
    for para in paragraphs:
        if id(para) in remove_ids:
            remove_paragraph(para, parents)


def apply_inline_conditionals(root: ET.Element, answers: dict) -> None:
    flags = condition_flags(answers)
    for para in root.iter(PARA_TAG):
        text = text_of(para)
        if "{%p if " not in text:
            continue

        def repl(match: re.Match) -> str:
            condition = match.group(1).strip()
            yes_text = match.group(2) or ""
            no_text = match.group(3) or ""
            return yes_text if flags.get(condition, False) else no_text

        resolved = INLINE_COND_RE.sub(repl, text)
        if resolved != text:
            set_paragraph_text(para, resolved)


def replace_placeholders_in_paragraph(paragraph: ET.Element, values: dict[str, str]) -> None:
    nodes = list(paragraph.iter(TEXT_TAG))
    if not nodes:
        return
    changed = False

    def repl(match: re.Match[str]) -> str:
        key = match.group(1).strip()
        if key in FALSE_PLACEHOLDERS:
            return key
        return values.get(key, "PENDIENTE")

    for node in nodes:
        original = node.text or ""
        if "{{" not in original:
            continue
        replaced = PH_RE.sub(repl, original)
        if replaced != original:
            node.text = replaced
            changed = True

    pieces = [node.text or "" for node in nodes]
    combined = "".join(pieces)
    if "{{" not in combined:
        return
    matches = list(PH_RE.finditer(combined))
    if not matches:
        return

    refs = []
    cursor = 0
    for idx, piece in enumerate(pieces):
        refs.append((idx, cursor, cursor + len(piece)))
        cursor += len(piece)

    edits: dict[int, list[tuple[int, int, str]]] = {idx: [] for idx in range(len(nodes))}
    for match in matches:
        replacement = repl(match)
        touched = [ref for ref in refs if ref[1] < match.end() and ref[2] > match.start()]
        if not touched:
            continue
        first_idx = touched[0][0]
        for idx, start, end in touched:
            local_start = max(match.start(), start) - start
            local_end = min(match.end(), end) - start
            edits[idx].append((local_start, local_end, replacement if idx == first_idx else ""))

    for idx, node in enumerate(nodes):
        text = node.text or ""
        for start, end, replacement in sorted(edits[idx], key=lambda item: item[0], reverse=True):
            text = text[:start] + replacement + text[end:]
        node.text = text


def materialize_text_newlines(root: ET.Element) -> None:
    parents = parent_map(root)
    for text_node in list(root.iter(TEXT_TAG)):
        text = text_node.text or ""
        if "\n" not in text:
            continue
        run = parents.get(text_node)
        if run is None or run.tag != RUN_TAG:
            continue
        parts = text.split("\n")
        children = list(run)
        index = children.index(text_node)
        text_node.text = parts[0]
        insert_at = index + 1
        for part in parts[1:]:
            br = ET.Element(BR_TAG)
            new_text = ET.Element(TEXT_TAG)
            new_text.set(f"{{{XML_NS}}}space", "preserve")
            new_text.text = part
            run.insert(insert_at, br)
            run.insert(insert_at + 1, new_text)
            insert_at += 2


def polish_bt_text(root: ET.Element, answers: dict) -> None:
    if answers.get("tipo_suministro") != "BT":
        return
    for para in root.iter(PARA_TAG):
        text = text_of(para).strip()
        if text.startswith("La instalación partirá en BT/MT "):
            set_paragraph_text(
                para,
                "La instalación partirá en baja tensión desde la red de la compañía suministradora, a través de un "
                "armario de medida de Baja Tensión situado en las proximidades de la instalación. La medida del "
                "consumo eléctrico se realizará en Baja Tensión, a 400/230 V en corriente alterna.",
            )
        elif text.startswith("El transformador de potencia instalado en el CT"):
            set_paragraph_text(
                para,
                "No se proyecta centro de transformación propio, al tratarse de un suministro en baja tensión desde la red de distribución existente.",
            )
        elif text.startswith("NO APLICA, puesto que, al tratarse de una instalación con un CT particular"):
            set_paragraph_text(
                para,
                "La derivación individual partirá del armario de medida de Baja Tensión y alimentará el cuadro general de protección y mando de la instalación.",
            )
        elif text.startswith("Desde el CT de "):
            set_paragraph_text(
                para,
                "Desde el armario de medida de Baja Tensión se alimenta el cuadro principal de baja tensión, denominado Cuadro General de Baja Tensión (CGBT).",
            )
        elif text.startswith("Por ello, se instalará un descargador de sobretensiones en la acometida desde el transformador"):
            set_paragraph_text(para, "Por ello, se instalará un descargador de sobretensiones en la alimentación al CGBT.")
        elif text == "PENDIENTE DE DEFINICIÓN.":
            rows, total_w = luminaires(answers)
            set_paragraph_text(para, alumbrado_rule_text(answers, total_w))


def polish_location_text(root: ET.Element, answers: dict) -> None:
    for para in root.iter(PARA_TAG):
        text = text_of(para).strip()
        if "en el polígono no consta, parcela no consta" in text:
            direccion = get_answer(answers, "direccion_obra")
            municipio = get_answer(answers, "municipio_obra")
            provincia = get_answer(answers, "provincia_obra")
            tipo = get_answer(answers, "tipo_instalacion", "instalación")
            set_paragraph_text(
                para,
                f"La finalidad del proyecto es el suministro de energía eléctrica para la instalación de la {tipo} "
                f"ubicada en {direccion}, en el término municipal de {municipio} ({provincia}).",
            )


def polish_usage_text(root: ET.Element, answers: dict) -> None:
    tipo = get_answer(answers, "tipo_instalacion", "instalación")
    nombre = get_answer(answers, "nombre_corto", tipo)
    for para in root.iter(PARA_TAG):
        text = text_of(para).strip()
        if text.startswith("Al tratarse de una ") and "cuyo " in text and "ITC-BT-29 y 30" in text:
            if tipo == "EBAR":
                replacement = (
                    f"Al tratarse de una {tipo}, cuyo uso principal es el bombeo de aguas residuales hasta la "
                    f"estación depuradora para su tratamiento y posterior vertido en condiciones adecuadas, la "
                    f"instalación {nombre} contará con los emplazamientos y zonas técnicas necesarios para su "
                    f"funcionamiento. En consecuencia, podrán existir zonas con características especiales según "
                    f"las ITC-BT-29 y 30, además de las prescripciones generales de las ITC-BT-19 a 24."
                )
            elif tipo == "EDAR":
                replacement = (
                    f"Al tratarse de una {tipo}, cuyo uso principal es la depuración de aguas residuales para su "
                    f"vertido en condiciones adecuadas, la instalación {nombre} contará con los edificios, zonas "
                    f"de proceso y servicios auxiliares necesarios para su funcionamiento. En consecuencia, podrán "
                    f"existir zonas con características especiales según las ITC-BT-29 y 30, además de las "
                    f"prescripciones generales de las ITC-BT-19 a 24."
                )
            else:
                replacement = (
                    f"Al tratarse de una instalación industrial, cuyo uso principal es el desarrollo de la actividad "
                    f"prevista y la alimentación de equipos de proceso, servicios auxiliares y sistemas de control, "
                    f"podrán existir zonas con características especiales según las ITC-BT-29 y 30, además de las "
                    f"prescripciones generales de las ITC-BT-19 a 24."
                )
            set_paragraph_text(para, replacement)


def polish_luminaire_calculations(root: ET.Element, answers: dict) -> None:
    rows, total_w = luminaires(answers)
    parents = parent_map(root)
    replaced_once = False
    remove_later = []
    for para in root.iter(PARA_TAG):
        text = text_of(para).strip()
        if text.startswith("PLUMINARIAS ") and "resultado" in text:
            if replaced_once:
                remove_later.append(para)
                continue
            lines = []
            for row in rows:
                subtotal = row["cantidad"] * row["potencia"]
                lines.append(
                    f"PLUMINARIAS {row['tipo']} = {lum_value([row], 0, 'potencia')} W/ud · "
                    f"{lum_value([row], 0, 'cantidad')} ud = {format_decimal(subtotal)} W"
                )
            if lines:
                set_paragraph_text(para, "\n".join(lines))
                replaced_once = True
        elif "Potencia Alumb. Ext =" in text and "Tipo Luminaria" in text:
            parts = [f"{row['cantidad']:.0f} · {row['potencia']:.0f} W" for row in rows]
            set_paragraph_text(
                para,
                f"Potencia Alumb. Ext = {' + '.join(parts)} = {format_decimal(total_w)} W = {format_decimal(total_w / 1000)} kW",
            )
    for para in remove_later:
        remove_paragraph(para, parents)


def earth_calculation(answers: dict) -> dict[str, float] | None:
    length = as_float(get_answer(answers, "metros_cable_cu"))
    rods = as_float(get_answer(answers, "numero_picas"))
    if not length or not rods:
        return None
    resistivity = 150.0
    rod_resistance = resistivity / 2.0
    cable_resistance = 2.0 * resistivity / length
    rods_conductance = rods / rod_resistance
    total_conductance = (1.0 / cable_resistance) + rods_conductance
    total_resistance = 1.0 / total_conductance
    delta = as_float(get_answer(answers, "id_cgbt")) or 0.3
    contact_voltage = delta * total_resistance
    return {
        "length": length,
        "rods": rods,
        "rod_resistance": rod_resistance,
        "cable_resistance": cable_resistance,
        "rods_conductance": rods_conductance,
        "total_conductance": total_conductance,
        "total_resistance": total_resistance,
        "delta": delta,
        "contact_voltage": contact_voltage,
    }


def polish_earth_calculations(root: ET.Element, answers: dict) -> None:
    calc = earth_calculation(answers)
    if not calc:
        return
    rods_count = format_decimal(calc["rods"], 0)
    for para in root.iter(PARA_TAG):
        text = text_of(para).strip()
        if text.startswith("Rcable = 2 x"):
            set_paragraph_text(
                para,
                f"Rcable = 2 x (150/{format_decimal(calc['length'], 0)}) = "
                f"{format_decimal(calc['cable_resistance'])} Ω.",
            )
        elif text.startswith("∑ 1/Rpica"):
            set_paragraph_text(
                para,
                f"∑ 1/Rpica = {rods_count} x (1/75) = "
                f"{format_decimal(calc['rods_conductance'], 4)}.",
            )
        elif text.startswith("(1/Rt) = (1/Rpicas) + (1/Rcable)"):
            set_paragraph_text(
                para,
                f"(1/Rt) = (1/Rpicas) + (1/Rcable) = 1/{format_decimal(calc['cable_resistance'])} "
                f"+ {format_decimal(calc['rods_conductance'], 4)} = "
                f"{format_decimal(calc['total_conductance'], 4)}; Rt = 1/"
                f"{format_decimal(calc['total_conductance'], 4)} = {format_decimal(calc['total_resistance'])} Ω.",
            )
        elif text.startswith("Puesto que el diferencial de mayor sensibilidad"):
            set_paragraph_text(
                para,
                f"Puesto que el diferencial considerado es de {format_decimal(calc['delta'])} A, se obtiene "
                f"una tensión de contacto, en virtud de la ley de Ohm, de:",
            )
        elif text.startswith("V = I · R ="):
            set_paragraph_text(
                para,
                f"V = I · R = {format_decimal(calc['delta'])} · {format_decimal(calc['total_resistance'])} "
                f"= {format_decimal(calc['contact_voltage'])} V."
            )
        elif text.startswith("Valor, que es inferior a los 24V"):
            if calc["contact_voltage"] <= 24:
                set_paragraph_text(
                    para,
                    "Valor inferior a 24 V, por lo que se cumple la tensión límite convencional exigida "
                    "para locales húmedos e instalaciones de alumbrado exterior.",
                )
            else:
                set_paragraph_text(
                    para,
                    "Valor superior a 24 V; deberá reforzarse la red de tierra o revisarse el diseño hasta "
                    "garantizar el cumplimiento de la tensión límite convencional exigida.",
                )


def insert_rve_characteristics(root: ET.Element, answers: dict) -> None:
    if answers.get("lleva_rve") != "SI":
        return
    if any("{{Caracteristicas RVE}}" in text_of(para) or "{{Características RVE}}" in text_of(para) for para in root.iter(PARA_TAG)):
        return
    parents = parent_map(root)
    paragraphs = list(root.iter(PARA_TAG))
    for para in paragraphs:
        if "Potencia:" in text_of(para) and "Potencia RVE" in text_of(para):
            parent = parents.get(para)
            if parent is None:
                return
            new_para = copy.deepcopy(para)
            set_paragraph_text(new_para, f"Características principales: {rve_characteristics(answers)}")
            parent.insert(list(parent).index(para) + 1, new_para)
            return


def polish_energy_rating_pending(root: ET.Element) -> None:
    for para in root.iter(PARA_TAG):
        if text_of(para).strip() == "PENDIENTE DE DEFINICIÓN.":
            set_paragraph_text(
                para,
                "La calificación energética queda justificada conforme a los cálculos luminotécnicos y de eficiencia incluidos en el presente apartado.",
            )


def polish_fv_calculations(root: ET.Element, answers: dict) -> None:
    if answers.get("lleva_fv") != "SI":
        return
    peak = fv_peak_power(answers)
    is_cover = answers.get("ubicacion_fv") == "Cubierta"
    parents = parent_map(root)
    remove_later = []
    for para in root.iter(PARA_TAG):
        text = text_of(para)
        if "(Numero paneles FV*Potencia paneles)kWpico" in text:
            set_paragraph_text(para, text.replace("(Numero paneles FV*Potencia paneles)kWpico", f"{peak} kWp"))
        elif "(resultado multiplicacion)kWp" in text:
            set_paragraph_text(para, text.replace("(resultado multiplicacion)kWp", f"{peak} kWp"))
        elif text.strip().startswith("En nuestro caso, se opta por un sistema:") and "{%p if Cubierta%}" in text:
            tipo = installation_type(answers)
            if is_cover:
                set_paragraph_text(para, f"En nuestro caso, se opta por un sistema fijado a cubierta de la planta de la {tipo}, del siguiente tipo:")
            else:
                set_paragraph_text(para, f"En nuestro caso, se opta por un sistema fijado al suelo de la planta de la {tipo}, del siguiente tipo:")
        elif text.strip() == "{%p else %}" or text.strip() == "{%p endif %}":
            remove_later.append(para)
        elif text.strip().startswith("{%p if Cubierta%} fijado al suelo"):
            remove_later.append(para)
    for para in remove_later:
        remove_paragraph(para, parents)


def insert_photovoltaic_section(root: ET.Element, answers: dict) -> None:
    if answers.get("lleva_fv") != "SI":
        return
    parents = parent_map(root)
    for para in list(root.iter(PARA_TAG)):
        if text_of(para).strip().upper() != "INSTALACIÓN FOTOVOLTAICA.":
            continue
        parent = parents.get(para)
        if parent is None:
            return
        siblings = list(parent)
        current_index = siblings.index(para)
        following = " ".join(text_of(p) for p in siblings[current_index + 1 : current_index + 18] if p.tag == PARA_TAG)
        if any(marker in following for marker in ("{{Numero paneles FV}}", "{{Modelo placa}}", "{{Caracteristicas Placa}}", "DESCRIPCIÓN DE LA INSTALACIÓN FOTOVOLTAICA")):
            return
        base_index = current_index + 1
        strings = get_answer(answers, "placas_por_string_fv", "PENDIENTE")
        body = [
            fv_instalation_summary(answers),
            (
                f"El campo generador estará formado por {get_answer(answers, 'numero_paneles_fv', 'PENDIENTE')} "
                f"módulos fotovoltaicos {get_answer(answers, 'marca_placa', 'PENDIENTE')} "
                f"{get_answer(answers, 'modelo_placa', 'PENDIENTE')}, de potencia unitaria "
                f"{suffix(get_answer(answers, 'potencia_panel_fv'), ' Wp')}. La configuración de strings prevista es: {strings}."
            ),
            f"Características principales del módulo: {panel_characteristics(answers)}",
            "{{Aspecto Placa}}",
            (
                f"La conversión de energía se realizará mediante {get_answer(answers, 'numero_inversores_fv', 'PENDIENTE')} "
                f"inversor/es {get_answer(answers, 'marca_inversor', 'PENDIENTE')} "
                f"{get_answer(answers, 'modelo_inversor', 'PENDIENTE')}, con potencia "
                f"{get_answer(answers, 'potencia_inversores_fv', 'PENDIENTE')}."
            ),
            f"Características principales del inversor: {inverter_characteristics(answers)}",
            "{{Aspecto inversor}}",
        ]
        for offset, text in enumerate(body):
            new_para = copy.deepcopy(para)
            set_paragraph_text(new_para, text)
            parent.insert(base_index + offset, new_para)
        return


def image_or_note(placeholder: str, answers: dict) -> tuple[Path | None, str]:
    if placeholder in {"{{Aspecto cargador}}", "{{Aspecto cargador}"}:
        marca = get_answer(answers, "marca_rve").lower()
        modelo = get_answer(answers, "modelo_rve").lower()
        path = equipment_image("RVE", marca, modelo)
        if path:
            return path, ""
        item = find_equipment("RVE", marca, modelo)
        aspect = clean_value(item.get("aspecto")) if item else ""
        if aspect:
            return None, f"Aspecto del cargador: {aspect}"
        return None, f"Aspecto del cargador {marca} {modelo}: pendiente de incorporar imagen de dimensiones de ficha técnica del fabricante."
    if placeholder == "{{Aspecto Placa}}":
        marca = get_answer(answers, "marca_placa")
        modelo = get_answer(answers, "modelo_placa")
        path = equipment_image("FV_PANEL", marca, modelo)
        if path:
            return path, ""
        return None, f"Aspecto de la placa fotovoltaica {marca} {modelo}: pendiente de incorporar imagen de dimensiones de ficha técnica del fabricante."
    if placeholder in {"{{Aspecto inversor}}", "{{Aspecto Inversor}}"}:
        marca = get_answer(answers, "marca_inversor")
        modelo = get_answer(answers, "modelo_inversor")
        path = equipment_image("FV_INVERTER", marca, modelo)
        if path:
            return path, ""
        return None, f"Aspecto del inversor {marca} {modelo}: pendiente de incorporar imagen de dimensiones de ficha técnica del fabricante."
    return None, ""


def iter_docx_paragraphs(container):
    for paragraph in container.paragraphs:
        yield paragraph
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_docx_paragraphs(cell)


def insert_placeholder_images(path: Path, answers: dict) -> None:
    placeholders = ["{{Aspecto cargador}}", "{{Aspecto cargador}", "{{Aspecto Placa}}", "{{Aspecto inversor}}", "{{Aspecto Inversor}}"]
    doc = Document(path)
    changed = False
    for paragraph in iter_docx_paragraphs(doc):
        for placeholder in placeholders:
            if placeholder not in paragraph.text:
                continue
            image_path, note = image_or_note(placeholder, answers)
            for run in paragraph.runs:
                run.text = ""
            if image_path and image_path.exists():
                paragraph.add_run().add_picture(str(image_path), width=Cm(10.5))
            else:
                paragraph.add_run(note or "Imagen pendiente de incorporar.")
            changed = True
            break
    if changed:
        doc.save(path)


def audit_docx(path: Path) -> dict:
    leftovers = []
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if not PART_RE.match(name):
                continue
            root = ET.fromstring(zf.read(name))
            for para in root.iter(PARA_TAG):
                text = text_of(para)
                if "{{" in text or "{%" in text or "PENDIENTE" in text or "{calcula" in text or "{suma" in text or "{resultado" in text:
                    leftovers.append(text[:250])
    return {"leftovers": leftovers, "leftover_count": len(leftovers)}


def generate_docx(answers: dict) -> Path:
    config = json.loads(QUESTIONS.read_text(encoding="utf-8"))
    template = TEMPLATES / config["plantilla"]
    values = build_values(answers)
    title = get_answer(answers, "titulo_proyecto", "memoria").replace("/", "-")
    safe_title = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÜÑáéíóúüñ._ -]+", "_", title).strip(" .")
    if len(safe_title) > 95:
        safe_title = safe_title[:95].rstrip()
    output = GENERATED / f"{time.strftime('%Y%m%d-%H%M%S')}-{int((time.time() % 1) * 1000):03d} - {safe_title}.docx"
    ET.register_namespace("w", WORD_NS)
    with zipfile.ZipFile(template, "r") as zin:
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if PART_RE.match(item.filename):
                    try:
                        root = ET.fromstring(data)
                    except ET.ParseError:
                        zout.writestr(item, data)
                        continue
                    normalize_multiline_inline_conditionals(root, answers)
                    apply_conditionals(root, answers)
                    apply_inline_conditionals(root, answers)
                    if item.filename == "word/document.xml":
                        insert_rve_characteristics(root, answers)
                        insert_photovoltaic_section(root, answers)
                    for para in root.iter(PARA_TAG):
                        replace_placeholders_in_paragraph(para, values)
                    if item.filename == "word/document.xml":
                        polish_bt_text(root, answers)
                        polish_location_text(root, answers)
                        polish_usage_text(root, answers)
                        polish_luminaire_calculations(root, answers)
                        polish_earth_calculations(root, answers)
                        polish_fv_calculations(root, answers)
                        polish_energy_rating_pending(root)
                    materialize_text_newlines(root)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
    insert_placeholder_images(output, answers)
    return output


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args: object) -> None:
        return

    def send_json(self, payload: dict, status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_file(self, path: Path, content_type: str) -> None:
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path in {"/", "/index.html"}:
            self.send_file(STATIC / "index.html", "text/html; charset=utf-8")
            return
        if parsed.path == "/api/questions":
            self.send_json(json.loads(QUESTIONS.read_text(encoding="utf-8")))
            return
        if parsed.path.startswith("/static/"):
            name = Path(unquote(parsed.path.removeprefix("/static/"))).name
            path = STATIC / name
            if path.suffix == ".css":
                self.send_file(path, "text/css; charset=utf-8")
            elif path.suffix == ".js":
                self.send_file(path, "application/javascript; charset=utf-8")
            else:
                self.send_error(404)
            return
        if parsed.path.startswith("/download/"):
            name = Path(unquote(parsed.path.removeprefix("/download/"))).name
            path = GENERATED / name
            if not path.exists():
                self.send_error(404)
                return
            data = path.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(path.name)}")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        self.send_error(404)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length).decode("utf-8")
        try:
            payload = json.loads(body or "{}")
        except json.JSONDecodeError:
            self.send_json({"ok": False, "error": "JSON no válido"}, HTTPStatus.BAD_REQUEST)
            return
        if parsed.path == "/api/save":
            DATA.joinpath("ultima_sesion.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            self.send_json({"ok": True})
            return
        if parsed.path == "/api/generate":
            answers = payload.get("answers", payload)
            DATA.joinpath(f"{time.strftime('%Y%m%d-%H%M%S')} - respuestas.json").write_text(
                json.dumps(answers, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            output = generate_docx(answers)
            report = audit_docx(output)
            self.send_json({"ok": True, "file": output.name, "download": f"/download/{quote(output.name)}", "audit": report})
            return
        self.send_error(404)


def main() -> None:
    port = int(os.environ.get("MEMORIA_PORT", "8766"))
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"Cuaderno de datos listo: http://127.0.0.1:{port}")
    print(f"Proyecto guardado en: {ROOT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nCerrando.")


if __name__ == "__main__":
    main()
