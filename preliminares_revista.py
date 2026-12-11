#!/usr/bin/env python3
# Copyright (C) 2026 Andrés Darío Izeta (IDACOR - CONICET / Universidad Nacional de Córdoba)
# ORCID: https://orcid.org/0000-0002-7209-2683
# Licencia: GNU General Public License v3.0 o posterior (GPL-3.0-or-later)
import re
"""
Generación de preliminares del número con estructura alineada al pipeline:
- <carpeta_00a>/salida/v<vol>n<num>a00a.pdf (y copia en salida_v<vol>n<num>/)
- <carpeta_00b>/salida/v<vol>n<num>a00b.pdf (y copia en salida_v<vol>n<num>/)
"""

from html import escape
from pathlib import Path
import shutil
from typing import Any
import yaml
import weasyprint


def _cargar_yaml(ruta: Path) -> dict[str, Any]:
    if not ruta.exists():
        return {}
    data = yaml.safe_load(ruta.read_text(encoding="utf-8"))
    return data if isinstance(data, dict) else {}


def _resolver_o_crear_carpeta_preliminar(
    raiz: Path,
    volumen: str,
    numero: str,
    sufijo_a: str,  # "00a" o "00b"
) -> Path:
    vol = str(volumen).strip()
    num = str(numero).strip()
    num_pad = num.zfill(2)
    suf = sufijo_a.strip().lower()

    candidatos_nombres = [
        f"volumen{vol}_n{num}_a{suf}",
        f"volumen {vol}_n{num}_a{suf}",
        f"volumen{vol}_n{num_pad}_a{suf}",
        f"volumen {vol}_n{num_pad}_a{suf}",
    ]
    for nombre in candidatos_nombres:
        cand = raiz / nombre
        if cand.exists() and cand.is_dir():
            return cand.resolve()

    for sub in sorted(raiz.iterdir()):
        if not sub.is_dir() or sub.name.startswith("."):
            continue
        low = sub.name.lower()
        if low.startswith("volumen") and f"_a{suf}" in low and (f"_n{num}_" in low or f"_n{num_pad}_" in low):
            return sub.resolve()

    carpeta_nueva = raiz / f"volumen{vol}_n{num}_a{suf}"
    carpeta_nueva.mkdir(parents=True, exist_ok=True)
    return carpeta_nueva.resolve()


def _buscar_yaml_en_carpeta(carpeta: Path, nombres_preferidos: list[str]) -> Path | None:
    for nom in nombres_preferidos:
        p = carpeta / nom
        if p.exists() and p.is_file():
            return p
    for p in sorted(carpeta.glob("*.yaml")):
        return p
    return None


def generar_00a(
    raiz: Path,
    carpeta_salida: Path,
    volumen: str,
    numero: str,
    anio: str,
    ruta_yaml_00a: Path | None = None,
) -> Path:
    """Genera v<vol>n<num>a00a.pdf en <carpeta_00a>/salida/ y lo copia a carpeta_salida."""
    raiz = Path(raiz).resolve()
    carpeta_salida = Path(carpeta_salida).resolve()
    carpeta_00a = _resolver_o_crear_carpeta_preliminar(raiz, volumen, numero, "00a")
    salida_00a = carpeta_00a / "salida"
    salida_00a.mkdir(parents=True, exist_ok=True)

    yaml_elegido = ruta_yaml_00a
    if yaml_elegido is None:
        yaml_elegido = _buscar_yaml_en_carpeta(
            carpeta_00a,
            [f"caratula_interior_v{volumen}n{numero}.yaml", "caratula_interior.yaml"],
        )
    if yaml_elegido is None:
        raiz_yaml = raiz / "caratula_interior.yaml"
        if raiz_yaml.exists():
            yaml_elegido = raiz_yaml

    cfg_00a = _cargar_yaml(yaml_elegido) if yaml_elegido else {}

    vol = str(cfg_00a.get("volumen", volumen)).strip()
    num = str(cfg_00a.get("numero", numero)).strip()
    yr = str(cfg_00a.get("anio", anio)).strip()
    lugar = str(cfg_00a.get("lugar_fecha", "Córdoba - Argentina")).strip()

    evaluadores = cfg_00a.get("evaluadores_volumen", [])
    if isinstance(evaluadores, list):
        texto_evaluadores = " / ".join(str(x).strip() for x in evaluadores if str(x).strip())
    else:
        texto_evaluadores = str(evaluadores or "").strip()

    if not texto_evaluadores:
        texto_evaluadores = "[Completar listado de evaluadores del presente volumen en caratula_interior.yaml]"

    posibles_tortuga = [
        carpeta_00a / "tortuga_rma.png",
        carpeta_00a / "tortuga_rma.svg",
        raiz / "assets" / "tortuga_rma.png",
        raiz / "assets" / "tortuga_rma.svg",
        raiz / "trama_v19n2.svg",
    ]
    logo_emblema = next((p.resolve().as_uri() for p in posibles_tortuga if p.exists()), "")

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<style>
  @page {{
    size: A4;
    margin: 18mm 20mm;
  }}
  body {{
    font-family: "Liberation Sans", "DejaVu Sans", Arial, sans-serif;
    color: #111111;
    margin: 0;
    padding: 0;
  }}
  .pagina-00a {{
    page-break-after: always;
    min-height: 255mm;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
  }}
  .pagina-00b-credits {{
    page-break-after: auto;
    font-size: 7.4pt;
    line-height: 1.28;
  }}
  .portada-titulo {{
    text-align: center;
    margin-top: 8mm;
  }}
  .portada-titulo h1 {{
    font-size: 46pt;
    letter-spacing: 3px;
    margin: 0;
    font-weight: 800;
    line-height: 1.0;
  }}
  .portada-titulo .subtitulo {{
    font-size: 15pt;
    font-weight: 700;
    margin-top: 4px;
  }}
  .emblema-box {{
    text-align: center;
    margin: 14mm auto;
  }}
  .emblema-box img {{
    max-width: 78mm;
    max-height: 88mm;
  }}
  .numero-linea {{
    text-align: center;
    font-size: 13pt;
    font-weight: 700;
    margin-bottom: 10mm;
  }}
  .pie-institucional {{
    text-align: center;
    font-size: 9.5pt;
    font-weight: 700;
    line-height: 1.45;
    border-top: 1px solid #222;
    padding-top: 4mm;
  }}
  .credits-header {{
    font-size: 9pt;
    font-weight: 800;
    letter-spacing: 0.6px;
    margin-bottom: 3mm;
    border-bottom: 1px solid #000;
    padding-bottom: 1.5mm;
  }}
  .bloque-titulo {{
    font-weight: 800;
    margin-top: 2.2mm;
    margin-bottom: 0.6mm;
    font-size: 7.6pt;
  }}
  .area-titulo {{
    font-weight: 700;
    margin-top: 1mm;
  }}
  .linea-dato {{
    margin: 0;
  }}
  .legal-box {{
    margin-top: 2.5mm;
    padding-top: 2mm;
    border-top: 1px solid #444;
    font-size: 7pt;
    line-height: 1.25;
  }}
  .issn-linea {{
    font-weight: 800;
    margin-top: 1.5mm;
  }}
</style>
</head>
<body>
  <section class="pagina-00a">
    <div class="portada-titulo">
      <h1>REVISTA</h1>
      <div class="subtitulo">del Museo de Antropología</div>
    </div>

    <div class="emblema-box">
      {f'<img src="{escape(logo_emblema)}" alt="Emblema RMA">' if logo_emblema else '<div style="border:1px dashed #666;padding:18mm;">[Emblema institucional]</div>'}
    </div>

    <div>
      <div class="numero-linea">
        Volumen {escape(vol)} Número {escape(num)} {escape(yr)} - {escape(lugar)}
      </div>
      <div class="pie-institucional">
        <div>UNIVERSIDAD NACIONAL DE CÓRDOBA</div>
        <div>FACULTAD DE FILOSOFÍA Y HUMANIDADES</div>
        <div>IDACOR - CONICET/UNC</div>
      </div>
    </div>
  </section>

  <section class="pagina-00b-credits">
    <div class="credits-header">REVISTA DEL MUSEO DE ANTROPOLOGÍA</div>

    <div class="bloque-titulo">DIRECTOR</div>
    <p class="linea-dato">[Completar Director y correo electrónico desde datos oficiales del número]</p>

    <div class="bloque-titulo">EDITORES</div>
    <p class="linea-dato"><span class="area-titulo">Arqueología:</span> [Completar editores de sección y correos]</p>
    <p class="linea-dato"><span class="area-titulo">Bioantropología:</span> [Completar editores de sección y correos]</p>
    <p class="linea-dato"><span class="area-titulo">Museología:</span> [Completar editores de sección y correos]</p>
    <p class="linea-dato"><span class="area-titulo">Antropología Social:</span> [Completar editores de sección y correos]</p>

    <div class="bloque-titulo">COMITÉ CIENTÍFICO ASESOR</div>
    <p class="linea-dato">[Completar integrantes del Comité Científico Asesor]</p>

    <div class="bloque-titulo">EDITORA ASISTENTE</div>
    <p class="linea-dato">[Completar Editora Asistente y correo electrónico]</p>

    <div class="bloque-titulo">EVALUADORES DEL PRESENTE VOLUMEN</div>
    <p class="linea-dato">{escape(texto_evaluadores)}</p>

    <div class="bloque-titulo">AUTORIDADES</div>
    <p class="linea-dato">Universidad Nacional de Córdoba, Rector: Mgter. Jhon Boretto Vicerrectora: Mgter. Mariela Marchisio</p>
    <p class="linea-dato">Facultad de Filosofía y Humanidades, Decana: Dra. Alejandra Castro Vicedecana: Dra. Andra Bocco</p>
    <p class="linea-dato">Museo de Antropología, Directora: Mgter. Celina Hafford</p>
    <p class="linea-dato">Instituto de Antropología de Córdoba (IDACOR-CONICET), Director: Dr. Andrés D. Izeta</p>

    <div class="legal-box">
      <p class="linea-dato">
        La Revista del Museo de Antropología es propiedad del Museo de Antropología de la Facultad de Filosofía y Humanidades de la Universidad Nacional de Córdoba. Permitida la reproducción de todo o partes citando la fuente. Domicilio postal: Av. Hipólito Yrigoyen 174, 5000, Córdoba, Argentina.
      </p>
      <p class="linea-dato" style="margin-top:1mm;">
        Indizada en: Scopus, Anthropological Index Online, REDIB, EBSCO Open Science Directory, DOAJ (versión on line), Latindex Catálogo Folio 18695, Núcleo Básico de Revistas Científicas Argentinas (Resolución 1855/13 del CONICET), PKP Index, SciELO, ERIPHLUS, MIAR, ROAD, BECYT, CIRC, LatinREV, Malena, Dialnet.
      </p>
      <div class="issn-linea">ISSN 1852-4826</div>
    </div>
  </section>
</body>
</html>
"""

    nombre_pdf = f"v{vol}n{num}a00a.pdf"
    ruta_pdf_local = salida_00a / nombre_pdf
    weasyprint.HTML(string=html, base_url=str(raiz)).write_pdf(str(ruta_pdf_local))

    carpeta_salida.mkdir(parents=True, exist_ok=True)
    ruta_pdf_global = carpeta_salida / nombre_pdf
    shutil.copy2(ruta_pdf_local, ruta_pdf_global)
    return ruta_pdf_global


def _extraer_autores_desde_yaml(raiz: Path, art: dict[str, Any]) -> str:
    raw = art.get("autores")
    if isinstance(raw, list) and raw:
        nombres = [a.get("nombre", "").strip() if isinstance(a, dict) else str(a).strip() for a in raw]
        return ", ".join(n for n in nombres if n)
    if isinstance(raw, str) and raw.strip():
        return raw.strip()
    art_id = str(art.get("id_ojs") or art.get("id") or "").strip()
    for p in sorted(raiz.glob(f"**/{art_id}_metadatos.yaml")) if art_id else []:
        data = _cargar_yaml(p)
        lista = data.get("autores") or []
        nombres = [str(a.get("nombre") or "").strip() for a in lista if isinstance(a, dict) and str(a.get("nombre") or "").strip()]
        if nombres:
            return ", ".join(nombres)
    return ""


def _formatear_rango_00b(paginas) -> str:
    txt = str(paginas or "").strip()
    if not txt:
        return ""
    partes = re.split(r"\s*[-–—]\s*", txt, maxsplit=1)
    if len(partes) == 2:
        ini, fin = partes[0].strip(), partes[1].strip()
        if ini.isdigit():
            ini = ini.zfill(2)
        if fin.isdigit():
            fin = fin.zfill(2)
        return f"{ini}-{fin}"
    return txt.zfill(2) if txt.isdigit() else txt



def _resolver_seccion_00b(raiz: Path, art: dict[str, Any]) -> str:
    sec_raw = str(art.get("seccion") or "General").strip() or "General"
    d_nom = str(art.get("dossier_nombre") or "").strip()
    if not d_nom:
        carpeta = str(art.get("carpeta") or "").strip()
        id_ojs = str(art.get("id_ojs") or "").strip()
        cod = str(art.get("codigo_publicacion") or "").strip()
        candidatos = []
        if carpeta:
            cpath = raiz / carpeta if not Path(carpeta).is_absolute() else Path(carpeta)
            candidatos.extend(cpath.glob("*_metadatos.yaml"))
        if id_ojs:
            candidatos.extend(raiz.rglob(f"{id_ojs}_metadatos.yaml"))
        if cod:
            for yp in raiz.rglob("*_metadatos.yaml"):
                if ".ejemplo" in str(yp):
                    continue
                try:
                    d = yaml.safe_load(yp.read_text(encoding="utf-8")) or {}
                    if str(d.get("codigo_publicacion") or "").strip() == cod:
                        candidatos.append(yp)
                        break
                except Exception:
                    pass
        for yp in candidatos:
            if yp.exists() and ".ejemplo" not in str(yp):
                try:
                    d = yaml.safe_load(yp.read_text(encoding="utf-8")) or {}
                    if not str(art.get("seccion") or "").strip() and d.get("seccion"):
                        sec_raw = str(d.get("seccion")).strip()
                    if d.get("dossier_nombre"):
                        d_nom = str(d.get("dossier_nombre")).strip()
                        break
                except Exception:
                    pass
    if d_nom and ("dossier" in sec_raw.lower() or "introducción" in sec_raw.lower() or "introduccion" in sec_raw.lower()):
        return f"Dossier — {d_nom}"
    return sec_raw

def generar_00b(
    raiz: Path,
    carpeta_salida: Path,
    volumen: str,
    numero: str,
    anio: str,
    resumen_articulos: list[dict[str, Any]],
) -> Path:
    raiz = Path(raiz).resolve()
    carpeta_salida = Path(carpeta_salida).resolve()
    carpeta_00b = _resolver_o_crear_carpeta_preliminar(raiz, volumen, numero, "00b")
    salida_00b = carpeta_00b / "salida"
    salida_00b.mkdir(parents=True, exist_ok=True)
    _ = _buscar_yaml_en_carpeta(carpeta_00b, [f"indice_v{volumen}n{numero}.yaml", "indice.yaml"])
    vol, num, yr = str(volumen).strip(), str(numero).strip(), str(anio).strip()

    secciones: list[tuple[str, list[dict[str, Any]]]] = []
    for art in resumen_articulos:
        sec = _resolver_seccion_00b(raiz, art)
        if not secciones or secciones[-1][0] != sec:
            secciones.append((sec, [art]))
        else:
            secciones[-1][1].append(art)

    bloques: list[str] = []
    for sec, items in secciones:
        bloques.append(f"<div class=\"sec-titulo\">{escape(sec)}</div>")
        for art in items:
            titulo = str(art.get("titulo") or "").strip()
            autores = _extraer_autores_desde_yaml(raiz, art)
            paginas = _formatear_rango_00b(art.get("paginas"))
            bloques.append(
                "<div class=\"art-item\">"
                f"<div class=\"art-titulo\">{escape(titulo)}</div>"
                "<table class=\"art-fila\"><tr>"
                f"<td class=\"art-aut\">{escape(autores)}</td>"
                "<td class=\"art-lid\"><div class=\"lider-linea\"></div></td>"
                f"<td class=\"art-pag\">{escape(paginas)}</td>"
                "</tr></table></div>"
            )

    html = f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><style>
@page {{ size: A4; margin: 13mm 18mm; }}
body {{ font-family: "Liberation Sans", "DejaVu Sans", Arial, sans-serif; font-size: 8.2pt; line-height: 1.18; color: #111; margin: 0; }}
.enc-tit {{ font-size: 12pt; font-weight: 700; margin: 0 0 1.5pt 0; }}
.enc-sub {{ font-size: 8.5pt; color: #444; margin: 0 0 8pt 0; border-bottom: 1pt solid #222; padding-bottom: 4pt; }}
.sec-titulo {{ font-size: 9.2pt; font-weight: 700; margin: 8pt 0 4pt 0; padding-bottom: 1.5pt; border-bottom: 0.75pt solid #222; break-after: avoid; }}
.art-item {{ margin-bottom: 3.5pt; break-inside: avoid; }}
.art-titulo {{ font-style: italic; font-weight: 400; margin-bottom: 1.5pt; }}
.art-fila {{ width: 100%; border-collapse: collapse; }}
.art-fila td {{ padding: 0; vertical-align: baseline; font-style: normal; font-weight: 400; }}
.art-aut {{ white-space: nowrap; padding-right: 5pt; max-width: 55%; overflow: hidden; text-overflow: ellipsis; }}
.art-lid {{ width: 100%; padding: 0 4pt; }}
.lider-linea {{ border-bottom: 1pt dotted #555; height: 0.65em; }}
.art-pag {{ white-space: nowrap; text-align: right; padding-left: 5pt; font-variant-numeric: tabular-nums; }}
</style></head><body>
<div class="enc-tit">Índice — Revista del Museo de Antropología</div>
<div class="enc-sub">Volumen {escape(vol)}, Número {escape(num)} ({escape(yr)})</div>
{"".join(bloques)}
</body></html>"""

    pdf_local = salida_00b / f"v{vol}n{num}a00b.pdf"
    weasyprint.HTML(string=html, base_url=str(raiz)).write_pdf(str(pdf_local))
    pdf_global = carpeta_salida / f"v{vol}n{num}a00b.pdf"
    shutil.copy2(pdf_local, pdf_global)
    return pdf_global
