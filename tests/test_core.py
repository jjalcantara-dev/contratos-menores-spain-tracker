import sys
from pathlib import Path
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import scraper_core as core


@pytest.fixture(autouse=True)
def sin_esperas(monkeypatch):
    monkeypatch.setattr(core.time, "sleep", lambda *_: None)
    monkeypatch.setattr(core, "WebDriverWait", MagicMock())


def _driver(paginas, total):
    driver = MagicMock()
    driver.find_elements.side_effect = paginas
    textos = {"textTotalVis": str(total), "textTotalPaginaasdasd": str(len(paginas))}
    driver.find_element.side_effect = lambda _by, id_: MagicMock(text=textos[id_.split(":")[-1]])
    return driver


def test_recorre_todas_las_paginas():
    paginas = list(core._recorrer_paginas(_driver([["a", "b"], ["c"]], 3)))
    assert paginas == [(1, ["a", "b"]), (2, ["c"])]


def test_falla_si_faltan_registros():
    with pytest.raises(core.ScrapeIncompleto):
        list(core._recorrer_paginas(_driver([["a", "b"], ["c"]], 4)))


def test_falla_si_no_puede_pasar_de_pagina(monkeypatch):
    monkeypatch.setattr(core, "WebDriverWait", MagicMock(side_effect=RuntimeError("lento")))
    with pytest.raises(core.ScrapeIncompleto, match="página 1 de 2"):
        list(core._recorrer_paginas(_driver([["a"], ["b"]], 2)))


def test_reintenta_y_se_recupera(monkeypatch):
    f = MagicMock(side_effect=[core.ScrapeIncompleto(), "ok"])
    monkeypatch.setattr(core, "_scrape_una_vez", f)
    assert core.scrape("url", "01-01-2026") == "ok"
    assert f.call_count == 2


def test_agota_reintentos(monkeypatch):
    monkeypatch.setattr(core, "_scrape_una_vez", MagicMock(side_effect=core.ScrapeIncompleto()))
    with pytest.raises(core.ScrapeIncompleto):
        core.scrape("url", "01-01-2026")


def test_sin_resultados_devuelve_ranking_vacio(monkeypatch):
    monkeypatch.setattr(core, "_scrape_una_vez", MagicMock(side_effect=core.SinResultados()))
    assert core.scrape("url", "01-01-2027").ranking == []
