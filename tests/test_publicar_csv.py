import sys
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import publicar_csv as pub

IMPORTE = "Importe adjudicación CON IVA (€)"


def _fila(exp, **extra):
    return {c: "" for c in pub.COLUMNAS} | {"Expediente": exp, "Fecha publicación": "2026-12-09"} | extra


def test_no_duplica_corrige_y_no_borra_datos():
    actuales = [_fila("1", **{IMPORTE: "10,00", "Adjudicatario": "A"})]
    filas = pub.unir(actuales, [_fila("1", **{IMPORTE: "12,00"}), _fila("2"), _fila("2"), _fila("")])
    assert [f["Expediente"] for f in filas] == ["1", "2"]
    assert (filas[0][IMPORTE], filas[0]["Adjudicatario"]) == ("12,00", "A")


def test_no_publica_datos_personales():
    f = pub.reducir(_fila("1", **{"NIF adjudicatario": "B1", "Dirección adjudicatario": "C/ X",
                                  "Descripción": "Pago a 12345678Z y X-1234567-L. Exp. 224/2020, CN-340A"}))
    assert set(f) == set(pub.COLUMNAS)
    assert f["Descripción"] == "Pago a [documento oculto] y [documento oculto]. Exp. 224/2020, CN-340A"


def test_desde_ultima_publicacion_con_margen():
    assert pub.desde([_fila("1"), _fila("2", **{"Fecha publicación": "2026-01-01 | 2026-11-30"})]) == date(2026, 11, 9)
    with pytest.raises(SystemExit):
        pub.desde([])


@pytest.mark.parametrize("completo", [True, False])
def test_descarga_y_une(tmp_path, monkeypatch, completo):
    destino = tmp_path / "c.csv"
    pub.escribir([_fila("1")], destino)
    monkeypatch.setattr(pub.ex, "OUTPUT_DIR", tmp_path)

    def exportar(dia):
        assert dia == "09-11-2026"
        pub.escribir([_fila("1"), _fila("2")], tmp_path / "contratos_detalle_desde_2026-11-09.csv")
        return completo
    monkeypatch.setattr(pub.ex, "exportar_desde", exportar)
    assert pub.main([str(destino)]) == 0
    assert [f["Expediente"] for f in pub.leer(destino)] == ["1", "2"]


def test_sin_novedades_deja_el_csv_igual(tmp_path, monkeypatch):
    destino = tmp_path / "c.csv"
    pub.escribir([_fila("1")], destino)
    antes = destino.read_bytes()
    monkeypatch.setattr(pub.ex, "OUTPUT_DIR", tmp_path)
    monkeypatch.setattr(pub.ex, "exportar_desde", lambda dia: True)
    pub.main([str(destino)])
    assert destino.read_bytes() == antes
