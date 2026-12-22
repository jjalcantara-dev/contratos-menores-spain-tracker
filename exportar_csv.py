"""
Exporta a CSV la ficha completa de cada contrato menor (una fila por contrato).
Combina la página de detalle con el XML oficial del anuncio de adjudicación.

Uso:
    python exportar_csv.py                # año actual
    python exportar_csv.py 2023           # año concreto
    python exportar_csv.py 2012-2025      # rango completo
    python exportar_csv.py --desde 21-12-2026   # solo lo publicado desde ese día

Genera output/contratos_detalle_<año>.csv (separador ';', se abre directo en Excel).
Con un rango genera además un CSV único: output/contratos_detalle_<inicio>-<fin>.csv
Si se interrumpe, al relanzarlo continúa donde se quedó.
"""

from __future__ import annotations

import csv
import json
import logging
import re
import sys
import time
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

from scraper_core import (
    SinResultados, URL_PERFIL, _abrir_busqueda, _con_reintentos,
    _get_with_retry, _parse_importe, _recorrer_paginas, init_driver, parse_años,
)

OUTPUT_DIR = Path("output")
MAX_FALLOS_SEGUIDOS = 6
PAUSA_FALLO         = 30   # segundos, se multiplica por los fallos seguidos
log = logging.getLogger(__name__)

# id del campo en la ficha web → columna del CSV
CAMPOS_WEB = {
    "text_Expediente":            "Expediente",
    "text_ObjetoContrato":        "Objeto del contrato",
    "text_Estado":                "Estado",
    "text_Resultado":             "Resultado",
    "text_Adjudicatario":         "Adjudicatario",
    "text_ImporteAdjudicacion":   "Importe adjudicación SIN IVA (€)",
    "text_Presupuesto":           "Presupuesto base SIN IVA (€)",
    "text_ValorContrato":         "Valor estimado (€)",
    "text_NumeroLicitadores":     "Nº licitadores",
    "text_TipoContrato":          "Tipo de contrato",
    "text_CPV":                   "CPV",
    "text_LugarEjecucion":        "Lugar de ejecución",
    "text_SistemaContratacion":   "Sistema de contratación",
    "text_Procedimiento":         "Procedimiento",
    "text_TipoTramitacion":       "Tramitación",
    "text_PresentacionOferta":    "Presentación de la oferta",
    "text_FinanciacionUE":        "Financiación UE",
    "text_OC_con":                "Órgano de contratación",
    "text_IdOrganoContratacion":  "Id órgano",
    "text_UbicacionOrganica":     "Ubicación orgánica",
    "text_EnlaceLicPLACE":        "Enlace",
}
COL_ADJ, COL_PRESUPUESTO, COL_VALOR = (
    "Importe adjudicación SIN IVA (€)", "Presupuesto base SIN IVA (€)", "Valor estimado (€)",
)
COLUMNAS = [
    "Expediente", "Objeto del contrato", "Descripción", "Estado", "Resultado",
    "Fecha adjudicación", "Fecha publicación", "Adjudicatario", "NIF adjudicatario",
    "Dirección adjudicatario", "CP adjudicatario", "Localidad adjudicatario", "Es PYME",
    COL_ADJ, "Importe adjudicación CON IVA (€)",
    COL_PRESUPUESTO, "Presupuesto base CON IVA (€)", COL_VALOR,
    "Nº licitadores", "Tipo de contrato", "Subtipo de contrato", "CPV", "Duración",
    "Lugar de ejecución", "Sistema de contratación", "Procedimiento", "Tramitación",
    "Presentación de la oferta", "Criterios de adjudicación", "Financiación UE",
    "Órgano de contratación", "Id órgano", "Ubicación orgánica",
    "Enlace", "Documento html", "Documento xml", "Documento pdf",
]
COLUMNAS_IMPORTE = {c for c in COLUMNAS if c.endswith("(€)")}
UNIDADES = {"DAY": "día(s)", "MON": "mes(es)", "ANN": "año(s)"}

JS_FICHA = """
const campos = {};
document.querySelectorAll('span[id*=":form1:text_"]').forEach(
    e => { campos[e.id.split(':form1:')[1]] = e.innerText.trim(); });
const docs = [...document.querySelectorAll('a[href*="GetDocumentById"]')].map(
    a => [a.querySelector('img')?.alt || a.innerText.trim(), a.href]);
return {campos, docs};
"""
JS_DESCARGAR = """
const cb = arguments[arguments.length - 1];
fetch(arguments[0]).then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); })
    .then(t => cb({texto: t}), e => cb({error: String(e)}));
"""

# ---------------------------------------------------------------------------
# Conversión de datos
# ---------------------------------------------------------------------------

def _num_web(texto: str) -> float | None:
    """'5.724,00' → 5724.0   |   '5724.0' → 5724.0"""
    texto = texto.replace("Euros", "").replace("EUR", "").replace("€", "").strip()
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return None


def _num_csv(valor: float | None) -> str:
    """Coma decimal, para que Excel en español lo trate como número."""
    return "" if valor is None else f"{valor:.2f}".replace(".", ",")


def _textos(nodo, ruta: str) -> list[str]:
    return [" ".join(e.text.split()) for e in nodo.findall(ruta) if e.text and e.text.strip()]


def _unir(valores: list[str]) -> str:
    return " | ".join(dict.fromkeys(valores))


def _suma(nodo, ruta: str) -> float | None:
    valores = _textos(nodo, ruta)
    return sum(float(v) for v in valores) if valores else None


def _raiz_xml(texto: str):
    """Raíz del XML. Algunos anuncios están cortados en el propio portal:
    en ese caso se aprovecha lo que se pudo leer.
    """
    try:
        return ET.fromstring(texto.encode("utf-8"))
    except ET.ParseError as exc:
        parser = ET.XMLPullParser(["start"])
        try:
            parser.feed(texto.encode("utf-8"))
        except ET.ParseError:
            pass
        _, raiz = next(iter(parser.read_events()), (None, None))
        if raiz is None:
            raise
        log.warning(f"XML incompleto en origen, se usa la parte legible: {exc}")
        return raiz


def parsear_xml(texto: str) -> dict:
    """Extrae del anuncio de adjudicación lo que la ficha web no muestra.
    Si hay varios lotes, une los textos con ' | ' y suma los importes.
    """
    raiz  = _raiz_xml(texto)
    proy  = "{*}ProcurementProject"
    res   = "{*}TenderResult"
    gana  = f"{res}/{{*}}WinningParty"
    total = f"{res}/{{*}}AwardedTenderedProject/{{*}}LegalMonetaryTotal"

    duracion = [
        f"{e.text} {UNIDADES.get(e.get('unitCode'), e.get('unitCode'))}"
        for e in raiz.findall(f"{proy}/{{*}}PlannedPeriod/{{*}}DurationMeasure")
    ]
    criterios = [
        " ".join(_textos(c, "{*}Description") + [f"({p})" for p in _textos(c, "{*}WeightNumeric")])
        for c in raiz.findall("{*}TenderingTerms/{*}AwardingTerms/{*}AwardingCriteria")
    ]
    pyme = {"true": "Sí", "false": "No"}
    return {
        "Descripción":             _unir(_textos(raiz, f"{proy}/{{*}}Description")),
        "Fecha adjudicación":      _unir([f[:10] for f in _textos(raiz, f"{res}/{{*}}AwardDate")]),
        "Fecha publicación":       _unir([f[:10] for f in _textos(raiz, "{*}IssueDate")]),
        "_ganadores":              _unir(_textos(raiz, f"{gana}/{{*}}PartyName/{{*}}Name")),
        "NIF adjudicatario":       _unir(_textos(raiz, f"{gana}/{{*}}PartyIdentification/{{*}}ID")),
        "Dirección adjudicatario": _unir(_textos(raiz, f"{gana}/{{*}}PostalAddress/{{*}}AddressLine/{{*}}Line")),
        "CP adjudicatario":        _unir(_textos(raiz, f"{gana}/{{*}}PostalAddress/{{*}}PostalZone")),
        "Localidad adjudicatario": _unir(_textos(raiz, f"{gana}/{{*}}PostalAddress/{{*}}CityName")),
        "Es PYME":                 _unir([pyme.get(v, v) for v in _textos(raiz, f"{res}/{{*}}SMEAwardedIndicator")]),
        "Subtipo de contrato":     _unir([e.get("name", "") for e in raiz.findall(f"{proy}/{{*}}SubTypeCode")]),
        "Duración":                _unir(duracion),
        "Criterios de adjudicación": _unir(criterios),
        COL_ADJ:                              _suma(raiz, f"{total}/{{*}}TaxExclusiveAmount"),
        "Importe adjudicación CON IVA (€)":   _suma(raiz, f"{total}/{{*}}PayableAmount"),
        COL_PRESUPUESTO:                      _suma(raiz, f"{proy}/{{*}}BudgetAmount/{{*}}TaxExclusiveAmount"),
        "Presupuesto base CON IVA (€)":       _suma(raiz, f"{proy}/{{*}}BudgetAmount/{{*}}TotalAmount"),
    }


def componer_fila(campos: dict, docs: list, xml: dict) -> dict:
    """Une ficha web, enlaces a documentos y datos del XML en una fila."""
    fila = {
        CAMPOS_WEB.get(k, k.removeprefix("text_")): " ".join(v.split())
        for k, v in campos.items() if v and not k.endswith("_lotes")   # solo dicen "Ver detalle"
    }
    for col in (COL_ADJ, COL_PRESUPUESTO, COL_VALOR):
        fila[col] = _num_web(fila.get(col, ""))
    for tipo, url in docs:
        tipo = tipo or "Otros documentos"
        fila[tipo] = f"{fila[tipo]} | {url}" if tipo in fila else url
    fila.update({k: v for k, v in xml.items() if v not in ("", None)})
    ganadores = fila.pop("_ganadores", "")
    fila.setdefault("Adjudicatario", ganadores)   # con lotes, la ficha no lo muestra
    return fila

# ---------------------------------------------------------------------------
# Descarga
# ---------------------------------------------------------------------------

def _fila_listado(fila, enlace: str) -> dict:
    """Datos básicos del listado, por si la ficha está vacía en el portal."""
    celda = lambda css: fila.find_element(By.CSS_SELECTOR, css).text.strip()
    estado, _, fecha = celda("td.tdEstado").partition("\n")
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", fecha)
    return {
        "Expediente":          celda("td.tdExpediente"),
        "Objeto del contrato": celda("td.tdTipoContratoLicOC"),
        "Estado":              estado.strip(),
        "Fecha adjudicación":  "-".join(reversed(m.groups())) if m else "",
        "Adjudicatario":       celda("td.tdFecha"),
        "Tipo de contrato":    celda("td.tdTipoContrato"),
        COL_ADJ:               _parse_importe(celda("td.tdImporte")),
        "Enlace":              enlace,
    }


def _listar_contratos(url_perfil: str, desde: str, hasta: str) -> dict[str, dict]:
    """Enlace de cada contrato → datos básicos que muestra el listado."""
    driver = init_driver()
    try:
        _abrir_busqueda(driver, url_perfil, desde, hasta)
        contratos = {}
        for _, filas in _recorrer_paginas(driver):
            for fila in filas:
                a = fila.find_element(By.CSS_SELECTOR, "a[href*='detalle_licitacion']")
                enlace = a.get_attribute("href")
                contratos[enlace] = _fila_listado(fila, enlace)
        return contratos
    finally:
        driver.quit()


def _id_evl(enlace: str) -> str:
    return parse_qs(urlparse(enlace).query).get("idEvl", [""])[0]


def _leer_contrato(driver, enlace: str) -> dict:
    _get_with_retry(driver, enlace, espera=5)
    WebDriverWait(driver, 20).until(
        lambda d: any(e.text.strip() for e in d.find_elements(By.CSS_SELECTOR, "[id$=':form1:text_Expediente']"))
    )
    ficha = driver.execute_script(JS_FICHA)

    # A veces el portal sirve la ficha de otro contrato: detectarlo y reintentar
    mostrado = ficha["campos"].get("text_EnlaceLicPLACE", "")
    if _id_evl(mostrado) != _id_evl(enlace):
        raise RuntimeError(f"El portal mostró otro contrato: {mostrado or 'sin enlace'}")

    anuncios = []
    for tipo, url in ficha["docs"]:
        if "xml" not in tipo.lower():
            continue
        r = driver.execute_async_script(JS_DESCARGAR, url)
        if "error" in r:
            raise RuntimeError(f"No se pudo descargar el XML: {r['error']}")
        if "<ContractAwardNotice" in r["texto"]:
            anuncios.append(parsear_xml(r["texto"]))
    # Si hubo rectificaciones, vale el anuncio más reciente
    xml = max(anuncios, key=lambda a: a["Fecha publicación"], default={})
    return {"Enlace": enlace, **componer_fila(ficha["campos"], ficha["docs"], xml)}


def _nuevo_driver():
    driver = init_driver()
    driver.set_script_timeout(60)
    return driver


def descargar_detalles(enlaces: list[str], ruta_progreso: Path) -> tuple[list[dict], list[str]]:
    """Devuelve (filas, enlaces fallidos). Guarda el progreso para poder reanudar."""
    hechos: dict[str, dict] = {}
    if ruta_progreso.exists():
        for linea in ruta_progreso.read_text(encoding="utf-8").splitlines():
            try:
                enlace, fila = json.loads(linea)
            except ValueError:
                continue   # línea a medias por una interrupción
            hechos[enlace] = fila
        log.info(f"Reanudando: {len(hechos)} contratos ya descargados.")

    pendientes = [e for e in enlaces if e not in hechos]
    for vuelta in (1, 2):   # segunda vuelta solo para los que fallaron
        if not pendientes:
            break
        fallidos, seguidos = [], 0
        driver = _nuevo_driver()
        try:
            with ruta_progreso.open("a", encoding="utf-8") as progreso:
                for n, enlace in enumerate(pendientes, 1):
                    try:
                        fila = _leer_contrato(driver, enlace)
                    except Exception as exc:
                        log.warning(f"Fallo en {enlace} (vuelta {vuelta}): {type(exc).__name__}: {exc}")
                        fallidos.append(enlace)
                        seguidos += 1
                        if seguidos >= MAX_FALLOS_SEGUIDOS:
                            log.error("El portal no responde. Se guarda lo descargado hasta ahora.")
                            fallidos.extend(pendientes[n:])
                            return [hechos[e] for e in enlaces if e in hechos], fallidos
                        # El portal deja de responder si va saturado: esperar cada vez más
                        driver.quit()
                        time.sleep(PAUSA_FALLO * seguidos)
                        driver = _nuevo_driver()
                        continue
                    seguidos = 0
                    hechos[enlace] = fila
                    progreso.write("\n" + json.dumps([enlace, fila], ensure_ascii=False))
                    progreso.flush()
                    if n % 25 == 0 or n == len(pendientes):
                        log.info(f"  {n}/{len(pendientes)} fichas")
                    time.sleep(0.3)   # cortesía con el servidor
        finally:
            driver.quit()
        pendientes = fallidos
    return [hechos[e] for e in enlaces if e in hechos], pendientes


def escribir_csv(filas: list[dict], ruta: Path) -> None:
    extras   = sorted({k for f in filas for k in f} - set(COLUMNAS))
    columnas = COLUMNAS + extras
    # utf-8-sig y ';' para que Excel en español lo abra bien con doble clic
    with ruta.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, columnas, delimiter=";", restval="")
        w.writeheader()
        for f in filas:
            w.writerow({k: _num_csv(v) if k in COLUMNAS_IMPORTE and not isinstance(v, str) else v for k, v in f.items()})


def unir_años(años: list[int]) -> Path:
    """Junta los CSV anuales ya generados en uno solo."""
    filas: list[dict] = []
    for year in años:
        ruta = OUTPUT_DIR / f"contratos_detalle_{year}.csv"
        if ruta.exists():
            with ruta.open(encoding="utf-8-sig", newline="") as fh:
                filas.extend(csv.DictReader(fh, delimiter=";"))
    destino = OUTPUT_DIR / f"contratos_detalle_{años[0]}-{años[-1]}.csv"
    escribir_csv(filas, destino)
    log.info(f"{destino}: {len(filas)} contratos en total.")
    return destino


def exportar_año(year: int) -> bool:
    hasta = "" if year >= date.today().year else f"31-12-{year}"
    return exportar(f"01-01-{year}", hasta, str(year))


def exportar_desde(texto: str) -> bool:
    """Exporta lo publicado desde un día (DD-MM-AAAA) hasta hoy."""
    try:
        dia = datetime.strptime(texto.replace("/", "-"), "%d-%m-%Y").date()
    except ValueError:
        sys.exit(f"Error: fecha no válida '{texto}'. Usa DD-MM-AAAA, por ejemplo 21-12-2026")
    return exportar(f"{dia:%d-%m-%Y}", "", f"desde_{dia:%Y-%m-%d}")


def exportar(desde: str, hasta: str, nombre: str) -> bool:
    """Exporta un periodo. Devuelve False si alguna ficha no se pudo descargar."""
    try:
        contratos = _con_reintentos(_listar_contratos, URL_PERFIL, desde, hasta)
    except SinResultados:
        log.warning(f"{nombre}: sin contratos publicados, se omite.")
        return True

    progreso = OUTPUT_DIR / f"contratos_detalle_{nombre}.progreso.jsonl"
    filas, fallidos = descargar_detalles(list(contratos), progreso)
    for enlace in fallidos:
        log.warning(f"{contratos[enlace]['Expediente']}: ficha no disponible, solo datos del listado.")
        filas.append(contratos[enlace])
    ruta = OUTPUT_DIR / f"contratos_detalle_{nombre}.csv"
    escribir_csv(filas, ruta)
    log.info(f"{ruta}: {len(filas)} de {len(contratos)} contratos.")
    if fallidos:
        log.error(f"{nombre}: {len(fallidos)} contratos sin ficha completa. Vuelve a lanzarlo para reintentarlos.")
        return False
    progreso.unlink(missing_ok=True)
    return True


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    OUTPUT_DIR.mkdir(exist_ok=True)
    if sys.argv[1:2] == ["--desde"]:
        if len(sys.argv) != 3:
            sys.exit("Uso: python exportar_csv.py --desde DD-MM-AAAA")
        sys.exit(0 if exportar_desde(sys.argv[2]) else 1)
    años       = parse_años(sys.argv[1:])
    resultados = [exportar_año(y) for y in años]
    if len(años) > 1:
        unir_años(años)
    sys.exit(0 if all(resultados) else 1)
