"""
senado_core.py
==============
Seguimiento Legislativo
Motor Principal (Conexión API y Parseo XML)

Obtiene el estado legislativo actual desde el servicio de
datos abiertos del Senado de Chile (XML).

Endpoint: https://tramitacion.senado.cl/wspublico/tramitacion.php
Parámetro: boletin=<NUMERO>  (solo el prefijo numérico, ej. 16552)
"""

import requests
import xml.etree.ElementTree as ET
import re
from datetime import datetime
from typing import Optional


# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

SENATE_API_BASE_URL = "https://tramitacion.senado.cl/wspublico/tramitacion.php"
REQUEST_TIMEOUT_SECONDS = 15


# ---------------------------------------------------------------------------
# HELPER: Extraer prefijo numérico del boletín
# ---------------------------------------------------------------------------

def extract_numeric_boletin(boletin_raw: str) -> Optional[str]:
    """
    Extrae el prefijo numérico de un boletín.
    "16552-12"   -> "16552"
    "13828-19-S" -> "13828"
    """
    if not boletin_raw or not isinstance(boletin_raw, str):
        return None
    match = re.match(r"^(\d+)", boletin_raw.strip())
    return match.group(1) if match else None


# ---------------------------------------------------------------------------
# FUNCIÓN PRINCIPAL: Consultar un boletín
# ---------------------------------------------------------------------------

def fetch_bill_status(boletin_raw: str) -> dict:
    """
    Obtiene el estado actual de un proyecto de ley desde la API del Senado.
    Siempre retorna un dict con las mismas claves — verificar result["success"].
    """
    result = {
        "success":               False,
        "boletin_raw":           boletin_raw,
        "boletin_api":           None,
        "titulo":                None,
        "camara_origen":         None,
        "urgencia_actual":       None,
        "etapa":                 None,
        "subetapa":              None,
        "estado":                None,
        "fecha_ingreso":         None,
        "iniciativa":            None,
        "ultimo_tramite_fecha":  None,
        "ultimo_tramite_desc":   None,
        "ultimo_tramite_camara": None,
        "fetched_at":            datetime.now().isoformat(timespec="seconds"),
        "error":                 None,
    }

    # Paso 1: Normalizar el número de boletín
    numeric_id = extract_numeric_boletin(boletin_raw)
    if not numeric_id:
        result["error"] = f"No se pudo extraer el ID numérico de '{boletin_raw}'."
        return result

    # Paso 2: Consultar la API del Senado
    try:
        response = requests.get(
            SENATE_API_BASE_URL,
            params={"boletin": numeric_id},
            timeout=REQUEST_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
    except requests.exceptions.ConnectionError:
        result["error"] = "Error de red: no se pudo conectar con la API del Senado."
        return result
    except requests.exceptions.Timeout:
        result["error"] = f"Tiempo de espera agotado ({REQUEST_TIMEOUT_SECONDS}s)."
        return result
    except requests.exceptions.RequestException as exc:
        result["error"] = f"Error en la solicitud: {exc}"
        return result

    # Paso 3: Validar que la respuesta es XML
    raw_text = response.text.strip()
    if not raw_text.startswith("<"):
        result["error"] = f"La API no retornó XML para '{boletin_raw}'. El boletín puede no existir."
        return result

    # Paso 4: Parsear el XML
    try:
        root = ET.fromstring(raw_text)
    except ET.ParseError as exc:
        result["error"] = f"Error al parsear XML: {exc}"
        return result

    # Paso 5: Extraer campos de <descripcion>
    desc = root.find(".//descripcion")
    if desc is None:
        result["error"] = "XML parseado correctamente pero no se encontró el bloque <descripcion>."
        return result

    def get_text(element, tag: str) -> Optional[str]:
        node = element.find(tag)
        if node is not None and node.text:
            return node.text.strip()
        return None

    result["boletin_api"]      = get_text(desc, "boletin")
    result["titulo"]           = get_text(desc, "titulo")
    result["camara_origen"]    = get_text(desc, "camara_origen")
    result["urgencia_actual"]  = get_text(desc, "urgencia_actual")
    result["etapa"]            = get_text(desc, "etapa")
    result["subetapa"]         = get_text(desc, "subetapa")
    result["estado"]           = get_text(desc, "estado")
    result["fecha_ingreso"]    = get_text(desc, "fecha_ingreso")
    result["iniciativa"]       = get_text(desc, "iniciativa")

    # Paso 6: Extraer el último trámite
    all_tramites = root.findall(".//tramite")
    if all_tramites:
        last = all_tramites[-1]
        result["ultimo_tramite_fecha"]  = get_text(last, "FECHA")
        result["ultimo_tramite_desc"]   = get_text(last, "DESCRIPCIONTRAMITE")
        result["ultimo_tramite_camara"] = get_text(last, "CAMARATRAMITE")

    result["success"] = True
    return result


# ---------------------------------------------------------------------------
# BATCH: Procesar lista completa desde la planilla
# ---------------------------------------------------------------------------

def fetch_all_bills(boletin_list: list) -> list:
    """
    Consulta el estado de una lista de boletines.
    Retorna los resultados en el mismo orden que la entrada.
    """
    results = []
    total = len(boletin_list)

    for index, boletin in enumerate(boletin_list, start=1):
        print(f"  [{index}/{total}] Consultando boletín {boletin} ...", end=" ", flush=True)
        data = fetch_bill_status(boletin)
        if data["success"]:
            print(f"OK  →  {data['etapa']}")
        else:
            print(f"ERROR  →  {data['error']}")
        results.append(data)

    return results


# ---------------------------------------------------------------------------
# DIAGNÓSTICO: Prueba de Fase 1
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    print("\n" + "=" * 65)
    print("  Seguimiento Legislativo")
    print("  Diagnóstico del Motor Principal")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 65 + "\n")

    # Boletines públicos de ejemplo (cualquier boletín válido funciona)
    BOLETINES = [
        "14260-13",
        "15480-25",
        "16441-07",
        "15862-13",
    ]

    results = fetch_all_bills(BOLETINES)

    print("\n" + "=" * 65)
    successes = sum(1 for r in results if r["success"])
    print(f"  RESULTADO: {successes}/{len(results)} boletines consultados exitosamente.")
    print("=" * 65 + "\n")
