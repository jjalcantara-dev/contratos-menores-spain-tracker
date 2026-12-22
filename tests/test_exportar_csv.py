import csv
import sys
from pathlib import Path
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import exportar_csv as ex

LOTE = """<cac:TenderResult><cbc:AwardDate>2026-09-14+02:00</cbc:AwardDate>
  <cac:WinningParty><cac:PartyIdentification><cbc:ID>{nif}</cbc:ID></cac:PartyIdentification></cac:WinningParty>
  <cac:AwardedTenderedProject><cac:LegalMonetaryTotal>
    <cbc:TaxExclusiveAmount>{sin}</cbc:TaxExclusiveAmount><cbc:PayableAmount>{con}</cbc:PayableAmount>
  </cac:LegalMonetaryTotal></cac:AwardedTenderedProject></cac:TenderResult>"""


def _xml(*lotes):
    return ('<?xml version="1.0" encoding="UTF-8"?><ContractAwardNotice xmlns="a" xmlns:cbc="b" xmlns:cac="c">'
            + "<cbc:IssueDate>2026-09-15+02:00</cbc:IssueDate>"
            + "".join(LOTE.format(nif=n, sin=s, con=c) for n, s, c in lotes) + "</ContractAwardNotice>")


@pytest.mark.parametrize("texto,esperado", [
    ("5.724,00", 5724.0), ("5724.0 ", 5724.0), ("6.926,04 Euros", 6926.04), ("", None),
])
def test_num_web(texto, esperado):
    assert ex._num_web(texto) == esperado


def test_xml_distingue_iva():
    d = ex.parsear_xml(_xml(("B1", "5724", "6926.04")))
    assert d[ex.COL_ADJ] == 5724.0
    assert d["Importe adjudicación CON IVA (€)"] == 6926.04
    assert d["NIF adjudicatario"] == "B1"
    assert d["Fecha adjudicación"] == "2026-09-14"


def test_xml_varios_lotes_suma_importes():
    d = ex.parsear_xml(_xml(("B1", "100", "121"), ("B2", "50", "60.5")))
    assert d[ex.COL_ADJ] == 150.0
    assert d["NIF adjudicatario"] == "B1 | B2"


def test_csv_ida_y_vuelta(tmp_path):
    fila = ex.componer_fila(
        {"text_Expediente": "X1", "text_ObjetoContrato": 'Obra; "A"\nB', "text_ImporteAdjudicacion": "5724.0", "text_Nuevo": "z"},
        [["Documento pdf", "http://p"]], {})
    ruta = tmp_path / "a.csv"
    ex.escribir_csv([fila], ruta)
    with ruta.open(encoding="utf-8-sig", newline="") as fh:
        leida = next(csv.DictReader(fh, delimiter=";"))
    assert leida["Objeto del contrato"] == 'Obra; "A" B'
    assert leida[ex.COL_ADJ] == "5724,00"
    assert leida["Nuevo"] == "z"   # los campos desconocidos no se pierden
    assert leida["Documento pdf"] == "http://p"


def test_unir_años_conserva_importes_y_columnas(tmp_path, monkeypatch):
    monkeypatch.setattr(ex, "OUTPUT_DIR", tmp_path)
    ex.escribir_csv([{"Expediente": "A", ex.COL_ADJ: 1234.5}], tmp_path / "contratos_detalle_2018.csv")
    ex.escribir_csv([{"Expediente": "B", "Extra": "e"}], tmp_path / "contratos_detalle_2020.csv")
    with ex.unir_años([2018, 2019, 2020]).open(encoding="utf-8-sig", newline="") as fh:
        a, b = csv.DictReader(fh, delimiter=";")
    assert (a["Expediente"], a[ex.COL_ADJ]) == ("A", "1234,50")
    assert (b["Expediente"], b["Extra"], b[ex.COL_ADJ]) == ("B", "e", "")


@pytest.fixture
def sin_red(monkeypatch):
    monkeypatch.setattr(ex, "init_driver", MagicMock())
    monkeypatch.setattr(ex.time, "sleep", lambda *_: None)


def test_descarga_reintenta_y_reanuda(tmp_path, monkeypatch, sin_red):
    leer = MagicMock(side_effect=[{"Expediente": "1"}, RuntimeError("saturado"), {"Expediente": "2"}])
    monkeypatch.setattr(ex, "_leer_contrato", leer)
    progreso = tmp_path / "p.jsonl"
    filas, fallidos = ex.descargar_detalles(["a", "b"], progreso)
    assert [f["Expediente"] for f in filas] == ["1", "2"] and fallidos == []
    # Relanzado, no vuelve a descargar nada
    assert ex.descargar_detalles(["a", "b"], progreso) == (filas, [])
    assert leer.call_count == 3


def test_descarga_se_detiene_si_el_portal_no_responde(tmp_path, monkeypatch, sin_red):
    leer = MagicMock(side_effect=RuntimeError("caído"))
    monkeypatch.setattr(ex, "_leer_contrato", leer)
    enlaces = [str(i) for i in range(20)]
    assert ex.descargar_detalles(enlaces, tmp_path / "p.jsonl") == ([], enlaces)
    assert leer.call_count == ex.MAX_FALLOS_SEGUIDOS


def test_xml_cortado_aprovecha_lo_legible():
    completo = _xml(("B1", "100", "121"))
    d = ex.parsear_xml(completo[:completo.index("<cbc:PayableAmount>") + 8])
    assert (d["NIF adjudicatario"], d["Fecha adjudicación"]) == ("B1", "2026-09-14")
    assert d["Importe adjudicación CON IVA (€)"] is None


def test_detecta_ficha_de_otro_contrato(monkeypatch):
    monkeypatch.setattr(ex, "_get_with_retry", MagicMock())
    monkeypatch.setattr(ex, "WebDriverWait", MagicMock())
    base = "https://x/wps/poc?uri=deeplink:detalle_licitacion&idEvl="
    driver = MagicMock()
    driver.execute_script.return_value = {
        "campos": {"text_Expediente": "1", "text_EnlaceLicPLACE": base + "B%3D"}, "docs": []}
    with pytest.raises(RuntimeError, match="otro contrato"):
        ex._leer_contrato(driver, base + "A%3D")
    assert ex._leer_contrato(driver, base + "B%3D")["Expediente"] == "1"


def test_exportar_desde_una_fecha(tmp_path, monkeypatch):
    listar = MagicMock(return_value={"u1": {"Expediente": "1"}})
    monkeypatch.setattr(ex, "OUTPUT_DIR", tmp_path)
    monkeypatch.setattr(ex, "_listar_contratos", listar)
    monkeypatch.setattr(ex, "descargar_detalles", lambda e, p: ([{"Expediente": "1"}], []))
    assert ex.exportar_desde("21/12/2026")
    assert listar.call_args.args[1:] == ("21-12-2026", "")
    assert (tmp_path / "contratos_detalle_desde_2026-12-21.csv").exists()
    with pytest.raises(SystemExit):
        ex.exportar_desde("2026-12-21")
