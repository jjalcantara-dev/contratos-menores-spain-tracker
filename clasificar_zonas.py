"""
Clasifica por núcleo de población los contratos incluidos en el HTML de inversiones.

Uso:
    python clasificar_zonas.py ENTRADA.html SALIDA.html [CSV]

Solo toca los contratos de las pestañas de seguimiento que siguen en «General».
Con el CSV de exportar_csv.py usa también la descripción de cada contrato.
Lo que no indica un lugar reconocible se queda en «General»: no se adivina.

Copia además las reglas dentro del HTML: su botón «Importar CSV» clasifica con las mismas.

Campos que añade a cada contrato:
    z  = núcleo («Varios núcleos» si nombra más de uno)
    zs = lista de núcleos, solo cuando hay varios
    zw = texto que justifica la clasificación
"""

from __future__ import annotations

import csv
import json
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

GENERAL, VARIOS, VELEZ = "General", "Varios núcleos", "Vélez Málaga"
REGLAS = re.compile(r'(<script type="application/json" id="reglas">)(.*?)(</script>)', re.S)
DATOS = re.compile(r'(<script type="application/json" id="datos">)(.*?)(</script>)', re.S)

# El núcleo aparece por su nombre
NUCLEOS = {
    "Almayate":        r"almayate",
    "Benajarafe":      r"benaja\w*fe",
    "Cajiz":           r"\bcajiz",
    "Caleta de Vélez": r"\bcaleta\b(?! del sol)",
    "Chilches":        r"\bchilches",
    "El Trapiche":     r"\btrapiche",
    "Lagos":           r"\blagos\b",
    "Los Íberos":      r"\blos iberos",
    "Mezquitilla":     r"\bmezquitilla",
    "Torre del Mar":   r"\btorre del? mar\b|\btorre del m\.|(?<!\. )(?<!termino )\bt\.?-?m\b(?!\.?,? ?(?:de |en )?(?:vele|vm\b|v-m|algarrobo))",
    "Triana":          r"\btriana\b",
    "Valle-Niza":      r"\bvalle[ -]*(?:de )?niza",
}

# Letra del núcleo en los códigos del planeamiento: UE.CH-7, SUO.VM-3, SUP.T-12…
SECTOR = re.compile(r"\b(?:ue|suo|sup|sg)[ .-]{0,2}(vm|tra|ch|t|b|a|l|c|m)[ .-]{0,2}\d+")
LETRAS = {"vm": VELEZ, "tra": "El Trapiche", "ch": "Chilches", "t": "Torre del Mar", "b": "Benajarafe",
          "a": "Almayate", "l": "Lagos", "c": "Caleta de Vélez", "m": "Mezquitilla"}

# Calles, edificios y actos que solo existen en un núcleo
# (comprobados con otros contratos que sí lo nombran, OpenStreetMap o directorios de colegios)
LUGARES = {
    VELEZ: [
        r"teatro (?:del |el )?carmen", r"lope de vega", r"(?:palacio|marques) (?:del marques )?de beniel",
        r"san francisco", r"(?:centro de )?arte contemporaneo", r"casa (?:de )?cervantes",
        r"mu[sz]eo de velez", r"\bmuvel\b", r"museo de (?:la )?semana santa", r"centro (?:de estudi?os sobre )?(?:el |del )exilio",
        r"cerro (?:de )?san cristobal", r"cerro de los remedios", r"ermita (?:de )?(?:ntra\.? ?sra\.? |nuestra senora )de los remedios",
        r"plaza de las carmelitas", r"plaza de la constitucion", r"casa consistorial",
        r"feria de san miguel", r"merco ?velez", r"mercado mayorista", r"(?:infantil|guarderia)(?: municipal)? la fortaleza",
        r"vivar tellez", r"fernando (?:ruiz )?hierro", r"parque (?:infantil )?(?:de )?maria zambrano", r"jurado lorca",
        r"(?:avda\.?|avenida|fuente) (?:de )?las naciones", r"(?:real|barrio) (?:de )?la villa", r"\bcapuchinos\b",
        r"balcones del romeral", r"cerro del romeral", r"pueblo nuevo", r"barriada de la legion|barrio la legion",
        r"(?:ceip|colegio)\.?(?: publico)? (?:las naciones|jose luis villar|augusto santiago|axarquia|andalucia|juan herrera)",
        r"(?:ceip|colegio)\.? (?:nta\.?|ntra\.?|nuestra) (?:sra\.?|senora) (?:de )?(?:los )?remedios",
        r"(?:calle|c/) ?(?:pintor hidalgo|juan bautista hurtado|hermanos pinzon|puerta de granada|hojalateros|fray rafael|canalejas|artesanos)",
        r"camino de algarrobo", r"iglesia (?:de )?(?:santa maria|san juan)",
        # ubicados por el autor del HTML en la pestaña de inversiones municipales
        r"\bfortaleza\b", r"\balcazaba\b", r"\bmurallas?\b", r"ermita (?:de )?san sebastian", r"manuel valle", r"(?:calle|c/|carretera) ?(?:de )?loja",
        r"(?:calle|c/) ?(?:de )?cilla", r"cristo de medinaceli", r"jimenez puertas", r"camino de torrox", r"camino (?:de )?(?:los )?remanentes?",
        r"plaza (?:de )?(?:santa cruz|la concepcion|virgen de la esperanza)", r"\bla villa\b", r"sector vm-3",
    ],
    "Torre del Mar": [
        r"azucarera", r"(?:cultural|centro) (?:ntra\.? ?sra\.? |nuestra (?:senora|sra\.?) )del carmen", r"cana de azucar",
        r"(?:paseo|casa) (?:de )?larios", r"antonio checa", r"juan manuel azuaga", r"festival aereo", r"weekend beach",
        r"(?:ceip|colegio)\.?(?: publico)? (?:blas infante|custodio pugas?|vicente aleixand[re]{2})",
        r"(?:infantil|guarderia|escuela|cei)(?: municipal)? virgen del carmen", r"plaza antonio lopez rosique",
        r"plaza (?:de )?la axarquia", r"las melosas", r"conjunto europa|\bc\.europa", r"vina malaga", r"casa de la vina",
        r"valdepenas", r"calle carinena", r"infanta elena", r"doctor fleming", r"(?:calle|c/) ?eduardo iglesias",
        r"(?:parroquia|iglesia) (?:de )?san andres", r"carril de la culebra", r"las protegidas", r"santiago y santa ana", r"hogar virgen de la victoria",
    ],
    "Almayate":   [r"juan paniagua", r"\btoscanos\b"],
    "Benajarafe": [r"san faustino", r"francisco merino", r"\blos puertas\b"],
    "Lagos":      [r"caleta del sol"],
    "El Trapiche": [r"parque tecnoalimentario"],
    "Triana":     [r"juan porras"],
    "Valle-Niza": [r"castillo del? marques"],
}

# «Vélez-Málaga» es también el nombre del municipio: solo cuenta como núcleo
# si el texto habla de un sitio concreto y no es una fórmula administrativa.
VELEZ_NOMBRE = re.compile(r"\bvelez(?:[ -]*malaga)?\b|\bv\.?-?m\b")
ADMINISTRATIVO = re.compile(
    r"(?:municipio(?: de)?|termino municipal(?: de)?|t\.? ?m\.?(?: de)?|ayuntamiento(?: de)?|ayto\.?(?: de)?) "
    r"?(?:velez(?:[ -]*malaga)?|vm)\b")
SITIO = re.compile(
    r"(?:\bc/|\b(?:calles?|calleja|avda|avenida|plaza|plazoleta|paseo|parque|barri[oa]d?a?|biblioteca|iglesia|parroquia|convento|ceip|colegio|"
    r"ies|estadio|polideportivo|pabellon|piscina|mercado|cementerio|teatro|museo|centro historico|nucleo urbano|casco urbano|castillo|"
    r"rotonda|jardines|camino|callejon|cuesta|edificio|edf|edif|semana santa)\b)")
SITIO_DE_VELEZ = re.compile(SITIO.pattern + r"[^.;/]{0,60}?(?:de |en )?(?:velez(?:[ -]*malaga)?|vm)\b")


def normalizar(texto: str) -> str:
    sin_tildes = "".join(c for c in unicodedata.normalize("NFD", texto.lower()) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", sin_tildes)


def detectar(texto: str) -> dict[str, str]:
    """Núcleo → fragmento del texto que lo delata."""
    t, zonas = normalizar(texto), {}
    for zona, patron in NUCLEOS.items():
        if m := re.search(patron, t):
            zonas[zona] = m[0]
    for zona, patrones in LUGARES.items():
        if m := re.search("|".join(patrones), t):
            zonas.setdefault(zona, m[0])
    for m in SECTOR.finditer(t):
        zonas.setdefault(LETRAS[m[1]], m[0])
    if not zonas and (m := SITIO_DE_VELEZ.search(t)):
        if VELEZ_NOMBRE.search(ADMINISTRATIVO.sub(" ", m[0])):
            zonas[VELEZ] = m[0]
    return zonas


def clasificar(objeto: str, descripcion: str = "") -> dict:
    """El objeto manda; la descripción solo se mira si el objeto no aclara nada."""
    for texto, origen in ((objeto, ""), (descripcion, " (en la descripción)")):
        zonas = detectar(texto)
        if zonas:
            motivo = " · ".join(f"«{v.strip()[:60]}»" for v in zonas.values()) + origen
            if len(zonas) == 1:
                return {"z": next(iter(zonas)), "zw": motivo}
            return {"z": VARIOS, "zs": list(zonas), "zw": motivo}
    return {"z": GENERAL}


def _clave(c: dict) -> tuple:
    return c["fe"], c["c"], re.sub(r"[^a-z]", "", normalizar(c["ad"]))[:8]


def clasificar_datos(datos: dict, descripciones: dict[str, str]) -> None:
    for lista in ("seg", "seg2"):
        for c in datos[lista]:
            if c.get("z", GENERAL) == GENERAL and not c.get("zm"):   # zm = elegido a mano
                c.update(clasificar(c["t"], descripciones.get(c["r"], "") if lista == "seg2" else ""))

    # El mismo contrato puede estar en las dos pestañas con textos distintos:
    # si solo una aclara el núcleo, vale para la otra.
    claves = {l: Counter(map(_clave, datos[l])) for l in ("seg", "seg2")}
    pares = {_clave(c): c for c in datos["seg2"] if claves["seg2"][_clave(c)] == 1}
    for a in datos["seg"]:
        k = _clave(a)
        b = pares.get(k)
        if not b or claves["seg"][k] != 1 or not a["c"]:
            continue
        for destino, origen in ((a, b), (b, a)):
            if destino["z"] == GENERAL and not destino.get("zm") and origen.get("zw"):
                destino.update({x: origen[x] for x in ("z", "zs") if x in origen})
                destino["zw"] = f"{origen['zw']}, en la otra pestaña de seguimiento"
                break


def reglas() -> dict:
    """Las reglas en un formato que el HTML puede usar desde JavaScript."""
    return {
        "nucleos": NUCLEOS, "lugares": {z: "|".join(p) for z, p in LUGARES.items()},
        "sector": SECTOR.pattern, "letras": LETRAS, "velez": VELEZ, "velezNombre": VELEZ_NOMBRE.pattern,
        "administrativo": ADMINISTRATIVO.pattern, "sitioDeVelez": SITIO_DE_VELEZ.pattern,
    }


def a_json(valor) -> str:
    return json.dumps(valor, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")


def main() -> None:
    if len(sys.argv) not in (3, 4):
        sys.exit(__doc__)
    html = Path(sys.argv[1]).read_text(encoding="utf-8")
    datos = json.loads(DATOS.search(html)[2])
    descripciones, publicado = {}, []
    if len(sys.argv) == 4:
        with open(sys.argv[3], encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f, delimiter=";"):
                descripciones[r["Expediente"]] = r["Descripción"]
                publicado += re.findall(r"\d{4}-\d\d-\d\d", r["Fecha publicación"])
        datos["csvHasta"] = max(publicado + [datos.get("csvHasta", "")])   # hasta qué día hay contratos
    clasificar_datos(datos, descripciones)
    html = DATOS.sub(lambda m: f"{m[1]}\n{a_json(datos)}\n{m[3]}", html)
    html = REGLAS.sub(lambda m: f"{m[1]}\n{a_json(reglas())}\n{m[3]}", html)
    Path(sys.argv[2]).write_text(html, encoding="utf-8")
    for lista in ("seg", "seg2"):
        print(lista, dict(Counter(c["z"] for c in datos[lista]).most_common()))


if __name__ == "__main__":
    main()
