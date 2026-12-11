#!/usr/bin/env python3
# Copyright (C) 2026 Andrés Darío Izeta (IDACOR - CONICET / Universidad Nacional de Córdoba)
# ORCID: https://orcid.org/0000-0002-7209-2683
# Licencia: GNU General Public License v3.0 o posterior (GPL-3.0-or-later)
import asyncio
import base64
import urllib.parse
import urllib.request
import json
import io
import csv
import re
import subprocess
import os
import sys
from pathlib import Path
import openpyxl
import yaml
from nicegui import app, ui

from maquetar_rma import (
    buscar_archivo_epigrafes,
    cargar_config,
    normalizar_orcid,
    normalizar_rors,
    parsear_autores_y_afiliaciones_docx,
    parsear_epigrafes_docx,
    parsear_manuscrito,
    sugerir_titulo_corto,
)
from nuevo_articulo import (
    EXT_IMAGEN,
    EXT_TABLA,
    SECCIONES,
    _buscar_candidatos_recurso,
    _defaults_desde_carpeta,
    _detectar_id_ojs,
    _listar_archivos_por_ext,
    _sugerir_autor_corto,
    _yaml_dump_limpio,
)

from preliminares_revista import generar_00a
from drive_sync import DriveClient, extraer_folder_id

NOMBRE_APP = "COLCHIQUI"
VERSION_APP = "v1.1.0"
URL_REPO = "https://github.com/andresizeta/colchiqui"

RAIZ = Path(__file__).parent.resolve()
RUTA_LOGO = RAIZ / "assets" / "logo_rma.png"
if not RUTA_LOGO.exists() and (RAIZ / "logo_rma.png").exists():
    RUTA_LOGO = RAIZ / "logo_rma.png"

RUTA_LOGO_IDACOR = RAIZ / "assets" / "Logo-IDACOR.png"
if not RUTA_LOGO_IDACOR.exists() and (RAIZ / "Logo-IDACOR.png").exists():
    RUTA_LOGO_IDACOR = RAIZ / "Logo-IDACOR.png"

RUTA_LOGO_COLCHIQUI = RAIZ / "assets" / "colchiqui_logo.jpeg"
if not RUTA_LOGO_COLCHIQUI.exists() and (RAIZ / "colchiqui_logo.jpeg").exists():
    RUTA_LOGO_COLCHIQUI = RAIZ / "colchiqui_logo.jpeg"

app.add_static_files('/archivos', str(RAIZ))


def imagen_a_data_uri(ruta: Path | None) -> str:
    if ruta and ruta.exists():
        ext = ruta.suffix.lower().lstrip(".") or "png"
        if ext in ("svg", "sgv"):
            mime = "image/svg+xml"
        elif ext in ("jpg", "jpeg"):
            mime = "image/jpeg"
        else:
            mime = f"image/{ext}"
        b64 = base64.b64encode(ruta.read_bytes()).decode("ascii")
        return f"data:{mime};base64,{b64}"
    return ""


def buscar_archivo_salida(carpeta: Path, extension: str) -> Path | None:
    for base in (carpeta / "salida", carpeta):
        if base.exists() and base.is_dir():
            candidatos = [
                f for f in base.glob(f"*.{extension}")
                if f.is_file() and not f.name.startswith(("~$", "."))
            ]
            if candidatos:
                return max(candidatos, key=lambda p: p.stat().st_mtime)
    return None


RAIZ_DRIVE_CACHE = RAIZ / "drive_cache"


def _listar_carpetas_en_base(base: Path, estricta: bool = True) -> list[Path]:
    if not base.exists() or not base.is_dir():
        return []
    res = []
    for d in base.iterdir():
        if not d.is_dir() or d.name.startswith((".", "_")):
            continue
        if d.name in ("venv", ".venv", "assets", "templates", "drive_cache"):
            continue
        if estricta:
            if not (list(d.glob("*_manuscrito.docx")) or d.name.startswith("volumen") or list(d.glob("*_metadatos.yaml"))):
                continue
        res.append(d)
    return sorted(res, key=lambda p: p.name.lower())


def obtener_carpetas_articulos() -> list[Path]:
    if globals().get("estado", {}).get("modo_trabajo") == "drive":
        return _listar_carpetas_en_base(RAIZ_DRIVE_CACHE, estricta=False)
    return _listar_carpetas_en_base(RAIZ, estricta=True)


def precargar_datos_articulo(carpeta: Path, ruta_excel: str = "") -> dict:
    rev = cargar_config(RAIZ / "revista", obligatorio=False)
    secciones_disp = rev.get("secciones") or SECCIONES

    id_ojs = _detectar_id_ojs(carpeta)
    if not id_ojs:
        metas = list(carpeta.glob("*_metadatos.yaml"))
        id_ojs = metas[0].name[:-len("_metadatos.yaml")] if metas else carpeta.name

    ruta_meta = carpeta / f"{id_ojs}_metadatos.yaml"
    meta_prev = cargar_config(carpeta / f"{id_ojs}_metadatos", obligatorio=False) if ruta_meta.exists() else {}
    defs_carpeta = _defaults_desde_carpeta(carpeta.name, rev)

    ruta_ms = carpeta / f"{id_ojs}_manuscrito.docx"
    autores_docx = []
    afiliaciones_docx = {}
    titulo_sugerido = ""
    bloques_ms = []

    tiene_meta_previa = bool(meta_prev.get("autores"))
    if ruta_ms.exists() and not tiene_meta_previa:
        extraido = parsear_autores_y_afiliaciones_docx(ruta_ms)
        autores_docx = extraido.get("autores", [])
        for idx, af in enumerate(extraido.get("afiliaciones", []), 1):
            clave = str(af.get("clave") or idx)
            afiliaciones_docx[clave] = {
                "texto": str(af.get("texto", "")).strip(),
                "ror": str(af.get("ror", "")).strip(),
            }
        try:
            art_tmp = parsear_manuscrito(ruta_ms)
            bloques_ms = art_tmp.get("bloques_cuerpo", [])
            titulo_plano = re.sub(r"<[^>]+>", "", art_tmp.get("titulo_es", "")).strip()
            titulo_sugerido = sugerir_titulo_corto(titulo_plano)
        except Exception:
            pass

    autores_prev = meta_prev.get("autores") or []
    tiene_autores_prev = any(str(a.get("nombre", "")).strip() for a in autores_prev if isinstance(a, dict))
    autores_base = autores_prev if tiene_autores_prev else autores_docx
    if not autores_base:
        autores_base = [{"nombre": "", "orcid": "", "afiliacion": "1"}]

    af_prev = meta_prev.get("afiliaciones") or {}
    tiene_af_prev = isinstance(af_prev, dict) and any(
        str(v.get("texto", "")).strip() for v in af_prev.values() if isinstance(v, dict)
    )
    af_base = af_prev if tiene_af_prev else afiliaciones_docx
    if not af_base:
        af_base = {"1": {"texto": "", "ror": ""}}

    volumen = str(meta_prev.get("volumen") or defs_carpeta["volumen"])
    numero = str(meta_prev.get("numero") or defs_carpeta["numero"])
    anio = str(meta_prev.get("anio") or defs_carpeta["anio"])
    cod_prev = str(meta_prev.get("codigo_publicacion") or "").strip()
    cod_carpeta = defs_carpeta["codigo_publicacion"]
    codigo_pub = cod_carpeta if (cod_carpeta and cod_prev != cod_carpeta) else (
        cod_prev or cod_carpeta or f"v{int(volumen):02d}n{int(numero):02d}a01"
    )

    meta = {
        "formato": str(meta_prev.get("formato") or "tradicional"),
        "codigo_publicacion": codigo_pub,
        "seccion": str(meta_prev.get("seccion") or secciones_disp[0]),
        "dossier_nombre": str(meta_prev.get("dossier_nombre") or meta_prev.get("dossier") or ""),
        "volumen": volumen,
        "numero": numero,
        "anio": anio,
        "pagina_inicio": str(meta_prev.get("pagina_inicio") or "01"),
        "paginas": str(meta_prev.get("paginas") or ""),
        "doi": str(meta_prev.get("doi") or "https://doi.org/10.31048/"),
        "autor_corto": str(meta_prev.get("autor_corto") or _sugerir_autor_corto(autores_base)),
        "titulo_corto": str(meta_prev.get("titulo_corto") or titulo_sugerido),
        "recibido": str(meta_prev.get("recibido") or ""),
        "correcciones": str(meta_prev.get("correcciones") or ""),
        "aceptado": str(meta_prev.get("aceptado") or ""),
        "editor_seccion": str(meta_prev.get("editor_seccion") or ""),
        "editores_invitados": str(meta_prev.get("editores_invitados") or ""),
        "autores": autores_base,
        "afiliaciones": {str(k): v for k, v in af_base.items()},
    }

    if ruta_excel:
        datos_xl = leer_fila_excel(ruta_excel, id_ojs, meta["codigo_publicacion"], titulo_sugerido, meta["autor_corto"])
        for k, v in datos_xl.items():
            if k in meta and v:
                meta[k] = v

    ruta_rec = carpeta / f"{id_ojs}_recursos.yaml"
    rec_prev = cargar_config(carpeta / f"{id_ojs}_recursos", obligatorio=False) if ruta_rec.exists() else {}
    figs_out = {int(k): dict(v or {}) for k, v in (rec_prev.get("figuras") or {}).items() if str(k).isdigit()}
    tabs_out = {int(k): dict(v or {}) for k, v in (rec_prev.get("tablas") or {}).items() if str(k).isdigit()}

    if not figs_out and not tabs_out:
        ruta_epi = buscar_archivo_epigrafes(carpeta, id_ojs)
        if ruta_epi and ruta_epi.exists():
            epi = parsear_epigrafes_docx(ruta_epi)
            for num_f, datos_f in (epi.get("figuras") or {}).items():
                nf = int(num_f)
                prev_f = dict(figs_out.get(nf) or {})
                prev_f.setdefault("ancho", "columna")
                if datos_f.get("es"):
                    prev_f["es"] = datos_f["es"]
                if datos_f.get("en"):
                    prev_f["en"] = datos_f["en"]
                figs_out[nf] = prev_f
            for num_t, datos_t in (epi.get("tablas") or {}).items():
                nt = int(num_t)
                prev_t = dict(tabs_out.get(nt) or {})
                if datos_t.get("es"):
                    prev_t["es"] = datos_t["es"]
                if datos_t.get("en"):
                    prev_t["en"] = datos_t["en"]
                if datos_t.get("notas"):
                    prev_t["notas"] = datos_t["notas"]
                tabs_out[nt] = prev_t

    nums_fig_ms = [int(b["num"]) for b in bloques_ms if b.get("tipo") == "FIGURA"]
    nums_tab_ms = [int(b["num"]) for b in bloques_ms if b.get("tipo") == "TABLA"]
    todas_figs = sorted(set(figs_out.keys()) | set(nums_fig_ms))
    todas_tabs = sorted(set(tabs_out.keys()) | set(nums_tab_ms))

    imgs_disp = _listar_archivos_por_ext(carpeta, EXT_IMAGEN, ("figuras", "figura", "figures", "imagenes", "imágenes"))
    tabs_disp = _listar_archivos_por_ext(carpeta, EXT_TABLA, ("tablas", "tabla", "tables", "cuadros"))

    for nf in todas_figs:
        entry_f = dict(figs_out.get(nf) or {})
        cands = _buscar_candidatos_recurso(
            carpeta, id_ojs, nf, ("figura", "fig", "figure"), EXT_IMAGEN,
            ("figuras", "figura", "figures", "imagenes", "imágenes"),
        )
        if not entry_f.get("archivo") and cands:
            entry_f["archivo"] = cands[0]
        entry_f.setdefault("ancho", "columna")
        figs_out[nf] = entry_f

    for nt in todas_tabs:
        entry_t = dict(tabs_out.get(nt) or {})
        cands_t = _buscar_candidatos_recurso(
            carpeta, id_ojs, nt, ("tabla", "tab", "table", "cuadro"), EXT_TABLA,
            ("tablas", "tabla", "tables", "cuadros"),
        )
        if not entry_t.get("archivo") and cands_t:
            entry_t["archivo"] = cands_t[0]
        tabs_out[nt] = entry_t

    return {
        "id_ojs": id_ojs,
        "carpeta": carpeta,
        "secciones_disp": secciones_disp,
        "meta": meta,
        "figuras": figs_out,
        "tablas": tabs_out,
        "imgs_disp": imgs_disp,
        "tabs_disp": tabs_disp,
    }


RUTA_CONFIG_GUI = RAIZ / ".rma_gui_config.json"
RUTA_CREDENCIALES_GS = RAIZ / "credenciales_sheets.json"


def _leer_config_gui() -> dict:
    if RUTA_CONFIG_GUI.exists():
        try:
            data = json.loads(RUTA_CONFIG_GUI.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception:
            pass
    return {}


def _guardar_config_gui(**cambios):
    try:
        data = _leer_config_gui()
        data.update(cambios)
        RUTA_CONFIG_GUI.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _guardar_ultima_planilla(fuente: str):
    _guardar_config_gui(fuente_planilla=fuente)


def _leer_ultima_planilla() -> str:
    return str(_leer_config_gui().get("fuente_planilla", "")).strip()


def _normalizar_fecha_excel(valor) -> str:
    if valor is None:
        return ""
    if hasattr(valor, "strftime"):
        return valor.strftime("%d-%m-%Y")
    s = str(valor).strip()
    if not s or s == "-":
        return ""
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$", s)
    if m:
        d, mo, y = m.group(1).zfill(2), m.group(2).zfill(2), m.group(3)
        if len(y) == 2:
            y = "20" + y
        return f"{d}-{mo}-{y}"
    return s


def _normalizar_seccion_excel(valor: str) -> str:
    s = valor.strip()
    if not s or s == "-":
        return ""
    mapa = {
        "arqueo": "Arqueología",
        "arqueologia": "Arqueología",
        "arqueología": "Arqueología",
        "bio": "Bioantropología",
        "bioantropo": "Bioantropología",
        "bioantropologia": "Bioantropología",
        "bioantropología": "Bioantropología",
        "social": "Antropología Social",
        "antropo": "Antropología Social",
        "antropologia social": "Antropología Social",
        "antropología social": "Antropología Social",
        "dossier": "Dossier",
        "editorial": "Editorial",
        "nota": "Notas",
        "notas": "Notas",
        "reseña": "Reseñas",
        "resena": "Reseñas",
        "reseñas": "Reseñas",
    }
    return mapa.get(s.lower(), s)


def _cargar_filas_planilla(fuente: str, forzar_recarga: bool = False) -> list[list]:
    fuente = fuente.strip()
    if not fuente:
        return []
    if not forzar_recarga and estado.get("filas_planilla_cache"):
        return estado["filas_planilla_cache"]

    filas: list[list] = []
    if fuente.startswith(("http://", "https://")):
        m_id = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", fuente)
        if not m_id:
            raise ValueError("URL de Google Sheets no válida")
        sheet_id = m_id.group(1)
        m_gid = re.search(r"[#&?]gid=(\d+)", fuente)
        gid_num = int(m_gid.group(1)) if m_gid else None

        if RUTA_CREDENCIALES_GS.exists():
            import gspread
            gc = gspread.service_account(filename=str(RUTA_CREDENCIALES_GS))
            sh = gc.open_by_key(sheet_id)
            ws = sh.get_worksheet_by_id(gid_num) if gid_num is not None else sh.sheet1
            filas = ws.get_all_values()
        else:
            gid_param = f"&gid={gid_num}" if gid_num is not None else ""
            url_csv = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv{gid_param}"
            req = urllib.request.Request(url_csv, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                contenido = resp.read().decode("utf-8-sig")
            if contenido.lstrip().startswith("<!DOCTYPE html") or "<html" in contenido[:300].lower():
                raise PermissionError(
                    "La planilla es privada. Compartila como 'Cualquier persona con el enlace (Lector)'."
                )
            filas = list(csv.reader(io.StringIO(contenido)))
    else:
        ruta_arch = Path(fuente) if Path(fuente).is_absolute() else (RAIZ / fuente)
        if not ruta_arch.exists() or not ruta_arch.is_file():
            raise FileNotFoundError(f"No se encontró: {ruta_arch.name}")
        if ruta_arch.suffix.lower() == ".csv":
            contenido = ruta_arch.read_text(encoding="utf-8-sig")
            filas = list(csv.reader(io.StringIO(contenido)))
        else:
            wb = openpyxl.load_workbook(ruta_arch, data_only=True)
            hoja = wb.active
            filas = [list(r) for r in hoja.iter_rows(values_only=True)]

    estado["filas_planilla_cache"] = filas
    return filas


def leer_fila_excel(fuente_planilla: str, id_ojs: str, codigo_pub: str = "", titulo_ref: str = "", autor_ref: str = "") -> dict:
    try:
        filas = _cargar_filas_planilla(fuente_planilla)
    except Exception:
        return {}
    if not filas:
        return {}

    encabezados = [str(c).strip().lower() if c is not None else "" for c in filas[0]]

    def _norm_h(s: str) -> str:
        s = s.lower().strip()
        for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
            s = s.replace(a, b)
        return re.sub(r"\s+", " ", s)

    encabezados_norm = [_norm_h(h) for h in encabezados]

    def idx_col(*nombres: str) -> int | None:
        objetivos = [_norm_h(n) for n in nombres]
        for obj in objetivos:
            if obj in encabezados_norm:
                return encabezados_norm.index(obj)
        for obj in objetivos:
            if len(obj) >= 4:
                for i, h in enumerate(encabezados_norm):
                    if obj in h:
                        return i
        return None

    i_id = idx_col("id", "id ojs", "id_ojs", "ojs")
    i_orden = idx_col("orden", "nro", "numero_articulo")
    i_pag = idx_col("pag.", "pag", "paginas", "páginas")
    i_titulo = idx_col("titulos", "títulos", "titulo", "título")
    i_autores = idx_col("autores", "autor", "autor/es")
    i_seccion = idx_col("sección", "seccion")
    i_dossier = idx_col("dossier", "dossier_nombre", "nombre dossier")
    i_formato = idx_col("formato")
    i_editor = idx_col("editor/es", "editor de seccion", "editor seccion", "editor", "editores")
    i_edit_inv = idx_col("edit inv", "editores invitados", "editores_invitados", "editor invitado")
    i_envio = idx_col("envio", "fecha envio", "recibido", "fecha recibido", "recepcion")
    i_acep_c = idx_col("acep c", "acep. c", "aceptado corregido", "aceptado con correcciones", "correcciones")
    i_aceptado = idx_col("aceptado", "fecha aceptado", "aceptacion")
    i_doi = idx_col("doi")

    orden_objetivo = None
    m_ord = re.search(r"a(\d+)", str(codigo_pub), re.IGNORECASE)
    if m_ord:
        orden_objetivo = int(m_ord.group(1))

    fila_elegida = None

    if i_id is not None and id_ojs:
        for fila in filas[1:]:
            val = fila[i_id] if i_id < len(fila) else None
            if val is not None and re.sub(r"\.0$", "", str(val).strip()) == str(id_ojs).strip():
                fila_elegida = fila
                break

    if fila_elegida is None and i_orden is not None and orden_objetivo is not None:
        for fila in filas[1:]:
            val = fila[i_orden] if i_orden < len(fila) else None
            if val is not None and str(val).strip().isdigit() and int(str(val).strip()) == orden_objetivo:
                fila_elegida = fila
                break

    if fila_elegida is None and (titulo_ref or autor_ref):
        t_norm = re.sub(r"\W+", " ", titulo_ref.lower()).strip()
        a_norm = re.sub(r"\W+", " ", autor_ref.lower()).strip()
        for fila in filas[1:]:
            t_celda = str(fila[i_titulo]).lower() if (i_titulo is not None and i_titulo < len(fila) and fila[i_titulo]) else ""
            a_celda = str(fila[i_autores]).lower() if (i_autores is not None and i_autores < len(fila) and fila[i_autores]) else ""
            if t_norm and len(t_norm) > 10 and t_norm[:25] in re.sub(r"\W+", " ", t_celda):
                fila_elegida = fila
                break
            if a_norm and len(a_norm) > 3 and a_norm in re.sub(r"\W+", " ", a_celda):
                fila_elegida = fila
                break

    if fila_elegida is None:
        return {}

    def val_str(idx: int | None) -> str:
        if idx is None or idx >= len(fila_elegida) or fila_elegida[idx] is None:
            return ""
        s = str(fila_elegida[idx]).strip()
        return "" if s == "-" else s

    resultado = {}
    sec = _normalizar_seccion_excel(val_str(i_seccion))
    if sec:
        resultado["seccion"] = sec

    doss = val_str(i_dossier)
    if doss:
        resultado["dossier_nombre"] = doss

    fmt = val_str(i_formato).lower()
    if fmt in ("tradicional", "moderno"):
        resultado["formato"] = fmt

    ed = val_str(i_editor)
    if ed:
        resultado["editor_seccion"] = ed

    ed_inv = val_str(i_edit_inv)
    if ed_inv:
        resultado["editores_invitados"] = ed_inv

    rec = _normalizar_fecha_excel(fila_elegida[i_envio] if (i_envio is not None and i_envio < len(fila_elegida)) else None)
    if rec:
        resultado["recibido"] = rec

    corr = _normalizar_fecha_excel(fila_elegida[i_acep_c] if (i_acep_c is not None and i_acep_c < len(fila_elegida)) else None)
    if corr:
        resultado["correcciones"] = corr

    acep = _normalizar_fecha_excel(fila_elegida[i_aceptado] if (i_aceptado is not None and i_aceptado < len(fila_elegida)) else None)
    if acep:
        resultado["aceptado"] = acep

    pags = val_str(i_pag)
    if pags:
        resultado["paginas"] = pags
        m_p = re.match(r"^(\d+)", pags)
        if m_p:
            resultado["pagina_inicio"] = m_p.group(1)

    doi = val_str(i_doi)
    if doi:
        resultado["doi"] = doi if doi.startswith("http") else f"https://doi.org/{doi.lstrip('/')}"

    return resultado


def _cargar_svg_data_uri(nombre_base: str) -> str:
    for ext in (".svg", ".sgv"):
        ruta_svg = RAIZ / "assets" / f"{nombre_base}{ext}"
        if ruta_svg.exists():
            b64 = base64.b64encode(ruta_svg.read_bytes()).decode("ascii")
            return f"data:image/svg+xml;base64,{b64}"
    return ""


def _limpiar_texto_busqueda(s: str) -> str:
    s = s.strip()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"),
                 ("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"),
                 ("ñ", "n"), ("Ñ", "N")):
        s = s.replace(a, b)
    return s


def _consultar_orcid_query(q: str) -> list[dict]:
    params = urllib.parse.urlencode({"q": q, "rows": 10})
    url = f"https://pub.orcid.org/v3.0/expanded-search/?{params}"
    req = urllib.request.Request(
        url,
        headers={"Accept": "application/json", "User-Agent": f"{NOMBRE_APP}-Editorial-App/{VERSION_APP.lstrip('v')}"},
    )
    with urllib.request.urlopen(req, timeout=15) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    resultados = []
    for item in data.get("expanded-result", []) or []:
        oid = str(item.get("orcid-id", "")).strip()
        if not oid:
            continue
        nom_api = f"{item.get('given-names', '')} {item.get('family-names', '')}".strip()
        insts = item.get("institution-name") or []
        if isinstance(insts, str):
            insts = [insts]
        resultados.append({
            "orcid": oid,
            "url": f"https://orcid.org/{oid}",
            "nombre": nom_api or oid,
            "instituciones": ", ".join(dict.fromkeys(str(i).strip() for i in insts if str(i).strip())),
        })
    return resultados


def buscar_orcid_api(nombre_completo: str, afiliacion_texto: str = "") -> list[dict]:
    raw = nombre_completo.strip()
    if not raw:
        return []

    # Soportar tanto "Nombre Apellido" como "Apellido, Nombre"
    if "," in raw:
        lado_ap, lado_nom = [p.strip() for p in raw.split(",", 1)]
        nombres = lado_nom.split()
        apellidos = lado_ap.split()
    else:
        partes = raw.split()
        nombres = partes[:-1] if len(partes) >= 2 else []
        apellidos = [partes[-1]] if partes else []

    if not apellidos:
        return []

    ap_principal = apellidos[-1].strip(",")
    ap_limpio = _limpiar_texto_busqueda(ap_principal)

    resultados = []
    if nombres:
        nom_principal = nombres[0].strip(",")
        nom_limpio = _limpiar_texto_busqueda(nom_principal)
        # 1. Búsqueda flexible por apellido y prefijo del primer nombre (con y sin tildes)
        resultados = _consultar_orcid_query(f"family-name:{ap_principal} AND given-names:{nom_principal}*")
        if not resultados and (ap_limpio != ap_principal or nom_limpio != nom_principal):
            resultados = _consultar_orcid_query(f"family-name:{ap_limpio} AND given-names:{nom_limpio}*")

    # 2. Fallback por apellido completo si no hubo coincidencia con el primer nombre
    if not resultados:
        resultados = _consultar_orcid_query(f"family-name:{ap_principal}")
    if not resultados and ap_limpio != ap_principal:
        resultados = _consultar_orcid_query(f"family-name:{ap_limpio}")

    # Ordenar priorizando quienes tengan coincidencia con palabras clave de la afiliación
    if afiliacion_texto and resultados:
        palabras_af = {
            w.lower() for w in re.findall(r"[A-Za-zÁÉÍÓÚáéíóúÑñ]{4,}", afiliacion_texto)
            if w.lower() not in {"argentina", "facultad", "instituto", "departamento", "nacional", "universidad"}
        }
        if palabras_af:
            resultados.sort(
                key=lambda r: sum(1 for p in palabras_af if p in r["instituciones"].lower()),
                reverse=True,
            )

    return resultados


def _consultar_ror_endpoint(param_nombre: str, valor: str) -> list[dict]:
    params = urllib.parse.urlencode({param_nombre: valor})
    url = f"https://api.ror.org/v2/organizations?{params}"
    req = urllib.request.Request(
        url,
        headers={"Accept": "application/json", "User-Agent": f"{NOMBRE_APP}-Editorial-App/{VERSION_APP.lstrip('v')}"},
    )
    with urllib.request.urlopen(req, timeout=15) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    resultados = []
    for item in (data.get("items") or [])[:5]:
        org = item.get("organization") or item
        ror_url = str(org.get("id", "")).strip()
        if not ror_url:
            continue
        ror_cod = ror_url.rstrip("/").split("/")[-1]

        nombre_org = ""
        for nm in org.get("names") or []:
            tipos = nm.get("types") or []
            if "ror_display" in tipos or "label" in tipos:
                nombre_org = str(nm.get("value", "")).strip()
                if "ror_display" in tipos:
                    break
        if not nombre_org and org.get("names"):
            nombre_org = str(org["names"][0].get("value", "")).strip()

        pais = ""
        locs = org.get("locations") or []
        if locs:
            pais = str((locs[0].get("geonames_details") or {}).get("country_name", "")).strip()

        score = item.get("score")
        confianza = f"{int(round(float(score) * 100))}%" if isinstance(score, (int, float)) else ""
        resultados.append({
            "ror": ror_cod,
            "url": ror_url,
            "nombre": nombre_org or ror_cod,
            "pais": pais,
            "confianza": confianza,
            "elegido": bool(item.get("chosen")),
        })
    return resultados


def buscar_ror_api(texto_afiliacion: str) -> list[dict]:
    # Quitar correos electrónicos y códigos postales que confunden al buscador de ROR
    limpio = re.sub(r"[\w.+-]+@[\w-]+\.[\w.-]+", " ", texto_afiliacion)
    limpio = re.sub(r"\b[A-Z]?\d{4}[A-Z]{0,3}\b", " ", limpio)
    limpio = re.sub(r"\s+", " ", limpio).strip(" ,.;-")
    if not limpio:
        return []

    vistos = set()
    combinados = []

    def _agregar_unicos(lista: list[dict]):
        for r in lista:
            if r["ror"] not in vistos:
                vistos.add(r["ror"])
                combinados.append(r)

    # 1. Intentar primero con el parser de afiliación completa
    try:
        _agregar_unicos(_consultar_ror_endpoint("affiliation", limpio))
    except Exception:
        pass

    # 2. Dividir por separadores habituales (/, ;, -, .) y buscar cada institución por ?query=
    tramos = [t.strip(" ,.;-") for t in re.split(r"[/;|\n]+|\s+-\s+|,\s*", limpio) if len(t.strip()) >= 3]
    for tramo in tramos[:4]:
        # Omitir nombres de países o ciudades sueltas muy cortas
        if tramo.lower() in {"argentina", "chile", "brasil", "uruguay", "peru", "perú", "mexico", "méxico", "españa", "cordoba", "córdoba", "buenos aires", "caba"}:
            continue
        try:
            _agregar_unicos(_consultar_ror_endpoint("query", tramo))
        except Exception:
            pass

    # 3. Si aún no hay nada, buscar por el texto completo limpio usando ?query=
    if not combinados:
        _agregar_unicos(_consultar_ror_endpoint("query", limpio))

    return combinados[:8]


def _env_utf8() -> dict[str, str]:
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    return env


def abrir_en_sistema(ruta: str):
    if sys.platform == "win32":
        if hasattr(os, "startfile"):
            os.startfile(ruta)
        else:
            subprocess.Popen(["cmd", "/c", "start", "", ruta])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", ruta])
    else:
        subprocess.Popen(["xdg-open", ruta])


def leer_fasciculo_yaml() -> dict:
    ruta_f = RAIZ / "fasciculo.yaml"
    if ruta_f.exists():
        try:
            datos = yaml.safe_load(ruta_f.read_text(encoding="utf-8")) or {}
            if isinstance(datos, dict):
                return datos
        except Exception:
            pass
    return {
        "volumen": "19",
        "numero": "3",
        "anio": "2026",
        "pagina_inicial_numero": 7,
        "actualizar_metadatos_yaml": True,
        "articulos": [],
    }


def detectar_articulos_para_fasciculo(vol_filtro: str = "", num_filtro: str = "") -> list[dict]:
    encontrados = []
    for carp in obtener_carpetas_articulos():
        if carp.name.startswith("ejemplo_"):
            continue
        id_det = _detectar_id_ojs(carp)
        if not id_det:
            metas = list(carp.glob("*_metadatos.yaml"))
            id_det = metas[0].name[:-len("_metadatos.yaml")] if metas else ""
        if not id_det:
            continue

        ruta_meta = carp / f"{id_det}_metadatos.yaml"
        meta = cargar_config(carp / f"{id_det}_metadatos", obligatorio=False) if ruta_meta.exists() else {}
        vol = str(meta.get("volumen") or "").strip()
        num = str(meta.get("numero") or "").strip()

        if vol_filtro and vol and vol != str(vol_filtro).strip():
            continue
        if num_filtro and num and num != str(num_filtro).strip():
            continue

        cod = str(meta.get("codigo_publicacion") or "").strip()
        sec = str(meta.get("seccion") or "Artículos").strip()
        encontrados.append({
            "id": str(id_det),
            "codigo_publicacion": cod,
            "seccion": sec,
            "carpeta": carp.name,
        })

    encontrados.sort(key=lambda x: (x["codigo_publicacion"] or "zzz", x["carpeta"]))
    return encontrados


_cfg_init = _leer_config_gui()
estado = {
    "carpeta_actual": None,
    "fuente_planilla": str(_cfg_init.get("fuente_planilla", "")).strip(),
    "filas_planilla_cache": [],
    "filtro_texto": "",
    "modo_trabajo": str(_cfg_init.get("modo_trabajo", "local")).strip() or "local",
    "drive_folder_url": str(_cfg_init.get("drive_folder_url", "")).strip(),
    "drive_articulos_map": {},
}


def _obtener_drive_client() -> DriveClient:
    return DriveClient(RUTA_CREDENCIALES_GS)


@ui.page("/")
def pagina_principal():
    # Paleta institucional CONICET / IDACOR:
    # Celeste CONICET: #0c99d6 | Amarillo CONICET: #fdc42e | Negro: #000000 | Gris: #777777
    ui.colors(
        primary="#0c99d6",
        secondary="#16a34a",
        accent="#fdc42e",
        dark="#000000",
        info="#0c99d6",
        warning="#fdc42e",
        positive="#16a34a",
        negative="#dc2626",
    )
    ui.query("body").style("background-color: #f4f6f8; color: #000000;")

    ui.add_head_html("""
    <style>
        .rma-card {
            background: #ffffff;
            border: 1px solid #d9dfe6;
            border-radius: 12px;
            box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04);
        }
        .rma-item-activo {
            background-color: #e6f5fc !important;
            border-left: 4px solid #0c99d6 !important;
        }
        .rma-item-normal {
            border-left: 4px solid transparent;
        }
        .conicet-header {
            background: linear-gradient(90deg, #000000 0%, #063954 45%, #0c99d6 100%);
            border-bottom: 3px solid #fdc42e;
        }
        .btn-conicet-amarillo {
            background-color: #fdc42e !important;
            color: #000000 !important;
            font-weight: 700 !important;
        }
        .btn-conicet-amarillo:hover {
            background-color: #f5b818 !important;
        }
    </style>
    """)

    logo_rma_uri = imagen_a_data_uri(RUTA_LOGO)
    logo_idacor_uri = imagen_a_data_uri(RUTA_LOGO_IDACOR)
    logo_colchiqui_uri = imagen_a_data_uri(RUTA_LOGO_COLCHIQUI)

    # BARRA SUPERIOR INSTITUCIONAL (CONICET / IDACOR / RMA / COLCHIQUI)
    with ui.header().classes("conicet-header items-center justify-between text-white px-6 py-2.5 shadow-md"):
        with ui.row().classes("items-center gap-3.5"):
            if logo_rma_uri:
                ui.html(
                    f'<img src="{logo_rma_uri}" alt="RMA" '
                    'style="width: 42px; height: 42px; object-fit: contain; background: white; border-radius: 8px; padding: 3px; display: block;">'
                )
            if logo_idacor_uri:
                ui.html(
                    f'<img src="{logo_idacor_uri}" alt="IDACOR" '
                    'style="height: 42px; max-width: 110px; object-fit: contain; background: white; border-radius: 8px; padding: 3px 6px; display: block;">'
                )
            if logo_colchiqui_uri:
                ui.html(
                    f'<img src="{logo_colchiqui_uri}" alt="{NOMBRE_APP}" '
                    'style="height: 42px; max-width: 115px; object-fit: contain; background: white; border-radius: 8px; padding: 2px 6px; display: block;">'
                )

            def _accion_generar_00a():
                cfg_fasc = yaml.safe_load((RAIZ / "fasciculo.yaml").read_text(encoding="utf-8")) or {}
                vol = str(cfg_fasc.get("volumen", "19")).strip()
                num = str(cfg_fasc.get("numero", "3")).strip()
                yr = str(cfg_fasc.get("anio", "2026")).strip()
                salida = RAIZ / f"salida_v{vol}n{num}"
                pdf_00a = generar_00a(raiz=RAIZ, carpeta_salida=salida, volumen=vol, numero=num, anio=yr)
                ui.notify(f"Generado {pdf_00a.name}", type="positive")

            def _accion_generar_tapa():
                subprocess.run(["bash", str(RAIZ / "tapa.sh")], check=True, cwd=str(RAIZ))
                ui.notify("Tapas generadas correctamente", type="positive")

            ui.badge(VERSION_APP).style("background-color: #fdc42e; color: #000000;").classes("font-mono font-bold text-[11px] px-2 py-0.5")

        with ui.row().classes("items-center gap-2.5"):
            input_excel = ui.input(value=estado["fuente_planilla"], placeholder="Google Sheets URL, .csv o .xlsx").props("dark dense outlined").classes("w-64 text-xs")
            ui.button("Vincular Planilla", icon="table_view", on_click=lambda: vincular_excel(input_excel.value))                .props("outline color=white no-caps size=sm").classes("px-3 font-medium")
            ui.button("Portada/Contra (00a)", icon="menu_book", on_click=_accion_generar_00a)                .props("outline color=white no-caps size=sm").classes("px-3 font-medium")
            ui.button("Generar Tapas", icon="auto_stories", on_click=_accion_generar_tapa)                .props("outline color=white no-caps size=sm").classes("px-3 font-medium")
            ui.button("Cierre de Número", icon="library_books", on_click=lambda: abrir_cierre_fasciculo())                .props("unelevated no-caps").classes("btn-conicet-amarillo px-4 shadow-sm")

    # CONTENEDOR PRINCIPAL
    with ui.row().classes("w-full max-w-[1620px] mx-auto no-wrap p-5 gap-5 items-start"):
        # COLUMNA IZQUIERDA: Explorador de artículos
        with ui.element("div").classes("w-[345px] shrink-0 rma-card p-4"):
            with ui.row().classes("w-full items-center justify-between mb-2"):
                ui.label("Fuente de Artículos").style("color: #000000;").classes("text-xs font-bold uppercase tracking-wide")
                toggle_modo = ui.toggle(
                    {"local": "Local", "drive": "Google Drive"},
                    value=estado["modo_trabajo"],
                ).props("dense unelevated no-caps size=sm toggle-color=primary").classes("text-xs")

            caja_drive = ui.column().classes("w-full gap-1.5 mb-2.5 p-2 rounded-lg bg-sky-50 border border-sky-200")
            if estado["modo_trabajo"] != "drive":
                caja_drive.set_visibility(False)

            with caja_drive:
                input_drive_url = ui.input(
                    value=estado["drive_folder_url"],
                    placeholder="URL o ID de carpeta madre en Drive...",
                ).props("dense outlined bg-color=white").classes("w-full text-xs")
                lbl_estado_drive = ui.label(
                    "Conectado a Google Drive" if estado["drive_folder_url"] else "Pegá el link de la carpeta del número"
                ).style("color: #063954;").classes("text-[11px] leading-tight")
                with ui.row().classes("w-full gap-1.5"):
                    btn_sync_drive = ui.button(
                        "Sincronizar carpetas",
                        icon="cloud_sync",
                        on_click=lambda: sincronizar_indice_drive(input_drive_url.value, lbl_estado_drive, btn_sync_drive),
                    ).props("unelevated color=primary no-caps size=sm").classes("flex-1 text-xs font-medium")

            def cambiar_modo_trabajo(nuevo_modo: str):
                estado["modo_trabajo"] = nuevo_modo
                estado["carpeta_actual"] = None
                _guardar_config_gui(modo_trabajo=nuevo_modo)
                caja_drive.set_visibility(nuevo_modo == "drive")
                if nuevo_modo == "drive" and estado["drive_folder_url"] and not estado["drive_articulos_map"]:
                    sincronizar_indice_drive(estado["drive_folder_url"], lbl_estado_drive, btn_sync_drive)
                else:
                    refrescar_lista()
                    mostrar_bienvenida()

            toggle_modo.on_value_change(lambda e: cambiar_modo_trabajo(e.value))

            with ui.row().classes("w-full items-center justify-between mb-2"):
                ui.label("Artículos en Mesa de Trabajo").style("color: #000000;").classes("text-xs font-bold uppercase tracking-wide")
                ui.button(
                    icon="refresh",
                    on_click=lambda: (
                        sincronizar_indice_drive(input_drive_url.value, lbl_estado_drive, btn_sync_drive)
                        if estado["modo_trabajo"] == "drive"
                        else refrescar_lista()
                    ),
                ).props("flat round dense size=sm color=primary").tooltip("Actualizar lista")

            resumen_sidebar = ui.row().classes("w-full gap-2 mb-3")

            input_buscar = ui.input(placeholder="Filtrar por carpeta o ID...")                .props("dense outlined clearable")                .classes("w-full mb-3 text-xs")
            input_buscar.on_value_change(lambda e: aplicar_filtro(e.value or ""))

            with ui.scroll_area().classes("w-full h-[calc(100vh-295px)] pr-1"):
                lista_carpetas = ui.list().props("dense separator").classes("w-full")

            def aplicar_filtro(txt: str):
                estado["filtro_texto"] = txt.strip().lower()
                refrescar_lista()

            def refrescar_lista():
                todas = obtener_carpetas_articulos()
                reales = [c for c in todas if not c.name.startswith("ejemplo_")]
                cant_ok = sum(1 for c in reales if buscar_archivo_salida(c, "pdf") is not None)
                cant_pend = len(reales) - cant_ok

                resumen_sidebar.clear()
                with resumen_sidebar:
                    ui.badge(f"{cant_ok} compilados", color="positive").props("outline").classes("text-xs px-2 py-0.5 font-semibold")
                    ui.badge(f"{cant_pend} pendientes").props("outline").style("border: 1px solid #b45309; color: #92400e; background-color: #fffbeb !important;").classes("text-xs px-2 py-0.5 font-semibold")

                filtro = estado["filtro_texto"]
                lista_carpetas.clear()
                with lista_carpetas:
                    for carp in todas:
                        id_det = _detectar_id_ojs(carp) or carp.name
                        if filtro and (filtro not in carp.name.lower()) and (filtro not in str(id_det).lower()):
                            continue

                        tiene_pdf = buscar_archivo_salida(carp, "pdf") is not None
                        tiene_yaml = (carp / f"{id_det}_metadatos.yaml").exists()
                        es_activa = estado["carpeta_actual"] == carp

                        clase_item = "rma-item-activo" if es_activa else "rma-item-normal"
                        with ui.item(on_click=lambda c=carp: abrir_carpeta(c))                                .classes(f"cursor-pointer hover:bg-slate-50 rounded-r transition-colors py-2 px-2.5 {clase_item}"):
                            with ui.item_section().style("text-align: left !important; align-items: flex-start;"):
                                ui.label(carp.name)                                    .style("text-align: left !important; color: #000000;")                                    .classes("text-xs font-semibold w-full leading-snug")
                                with ui.row().classes("items-center gap-1.5 mt-1"):
                                    if id_det != carp.name:
                                        ui.label(f"OJS #{id_det}").style("color: #777777;").classes("text-[11px] font-mono font-medium")
                                    if tiene_pdf:
                                        ui.badge("PDF listo", color="positive").classes("text-[10px] px-1.5 py-0")
                                    elif tiene_yaml:
                                        ui.badge("YAML listo", color="primary").classes("text-[10px] px-1.5 py-0")
                                    else:
                                        ui.badge("Sin iniciar").style("background-color: #777777; color: #ffffff;").classes("text-[10px] px-1.5 py-0")

            refrescar_lista()

        # COLUMNA DERECHA: Área de trabajo principal
        panel_trabajo = ui.element("div").classes("flex-1 min-w-0 rma-card p-6")

        def mostrar_bienvenida():
            todas = [c for c in obtener_carpetas_articulos() if not c.name.startswith("ejemplo_")]
            cant_ok = sum(1 for c in todas if buscar_archivo_salida(c, "pdf") is not None)
            panel_trabajo.clear()
            with panel_trabajo:
                with ui.column().classes("w-full items-center text-center py-8 px-6 gap-4"):
                    with ui.row().classes("items-center justify-center gap-6"):
                        if logo_rma_uri:
                            ui.html(
                                f'<img src="{logo_rma_uri}" alt="RMA" '
                                'style="width: 72px; height: 72px; object-fit: contain;">'
                            )
                        if logo_idacor_uri:
                            ui.html(
                                f'<img src="{logo_idacor_uri}" alt="IDACOR" '
                                'style="height: 68px; max-width: 180px; object-fit: contain;">'
                            )
                        if logo_colchiqui_uri:
                            ui.html(
                                f'<img src="{logo_colchiqui_uri}" alt="{NOMBRE_APP}" '
                                'style="height: 72px; max-width: 180px; object-fit: contain;">'
                            )

                    with ui.row().classes("items-center gap-2"):
                        ui.label("Mesa de Trabajo Editorial — RMA").style("color: #000000;").classes("text-2xl font-bold")
                        ui.badge(VERSION_APP).style("background-color: #0c99d6; color: #ffffff;").classes("font-mono text-xs px-2 py-0.5")

                    ui.label(
                        "Seleccioná una carpeta de artículo en el panel izquierdo para revisar metadatos, "
                        "vincular figuras/tablas y compilar sus galeradas, o iniciá el cierre consolidado del número."
                    ).style("color: #777777;").classes("text-sm max-w-xl")

                    with ui.row().classes("gap-4 mt-2"):
                        with ui.card().style("border: 1px solid #0c99d6; background-color: #f0f9ff;").classes("px-6 py-3 items-center shadow-none"):
                            ui.label(str(len(todas))).style("color: #0c99d6;").classes("text-2xl font-bold")
                            ui.label("Artículos activos").style("color: #000000;").classes("text-xs font-medium")
                        with ui.card().classes("bg-emerald-50 border border-emerald-300 px-6 py-3 items-center shadow-none"):
                            ui.label(str(cant_ok)).classes("text-2xl font-bold text-emerald-700")
                            ui.label("Con galerada PDF").classes("text-xs font-medium text-emerald-900")
                        with ui.card().style("border: 1px solid #fdc42e; background-color: #fffbeb;").classes("px-6 py-3 items-center shadow-none"):
                            ui.label(str(len(todas) - cant_ok)).style("color: #000000;").classes("text-2xl font-bold")
                            ui.label("Pendientes").style("color: #777777;").classes("text-xs font-medium")

                    ui.button("Ir a Cierre de Número", icon="library_books", on_click=lambda: abrir_cierre_fasciculo())                        .props("unelevated no-caps").classes("btn-conicet-amarillo mt-3 px-6 py-2 shadow-sm")

                    ui.separator().classes("my-4 max-w-2xl")
                    with ui.column().classes("items-center gap-1 text-center"):
                        ui.label("Instituto de Antropología de Córdoba (IDACOR, CONICET - UNC)")                            .style("color: #000000;").classes("text-xs font-semibold")
                        ui.label("Desarrollo: Andrés Izeta y Bernarda Conte")                            .style("color: #777777;").classes("text-xs")
                        with ui.row().classes("items-center gap-1.5 mt-1"):
                            ui.icon("code", size="xs").style("color: #0c99d6;")
                            ui.link(f"{NOMBRE_APP} ({VERSION_APP}) — Código fuente y descargas: {URL_REPO}", URL_REPO, new_tab=True)                                .style("color: #0c99d6;").classes("text-xs font-medium underline")

        mostrar_bienvenida()

    # PIE DE PÁGINA INSTITUCIONAL PERMANENTE
    with ui.footer().style("background-color: #ffffff; border-top: 2px solid #0c99d6; color: #000000;").classes("px-6 py-2"):
        with ui.row().classes("w-full max-w-[1620px] mx-auto items-center justify-between text-xs"):
            with ui.row().classes("items-center gap-2"):
                if logo_idacor_uri:
                    ui.html(f'<img src="{logo_idacor_uri}" alt="IDACOR" style="height: 22px; object-fit: contain;">')
                ui.label("Instituto de Antropología de Córdoba (IDACOR, CONICET - UNC) · Desarrollo: Andrés Izeta y Bernarda Conte")                    .style("color: #000000;").classes("font-medium")
            with ui.row().classes("items-center gap-2.5"):
                if logo_colchiqui_uri:
                    ui.html(f'<img src="{logo_colchiqui_uri}" alt="{NOMBRE_APP}" style="height: 26px; object-fit: contain;">')
                ui.badge(VERSION_APP).style("background-color: #fdc42e; color: #000000;").classes("font-mono font-bold text-[11px]")
                ui.link("GitHub · Descargar última versión", URL_REPO, new_tab=True)                    .style("color: #0c99d6;").classes("font-semibold underline")

    def vincular_excel(fuente: str):
        fuente = fuente.strip()
        if not fuente:
            ui.notify("Pegá una URL de Google Sheets o el nombre de un .csv / .xlsx", type="warning")
            return
        try:
            filas = _cargar_filas_planilla(fuente, forzar_recarga=True)
            estado["fuente_planilla"] = fuente
            _guardar_ultima_planilla(fuente)
            origen = "Google Sheets (UTF-8)" if fuente.startswith(("http://", "https://")) else Path(fuente).name
            ui.notify(f"Planilla sincronizada ({max(0, len(filas) - 1)} filas) desde {origen}", type="positive")
            if estado["carpeta_actual"]:
                abrir_carpeta(estado["carpeta_actual"])
        except Exception as exc:
            ui.notify(f"No se pudo leer la planilla: {exc}", type="negative")

    def sincronizar_indice_drive(url_o_id: str, lbl_status=None, btn=None):
        url_limpia = (url_o_id or "").strip()
        if not url_limpia:
            ui.notify("Pegá la URL o ID de la carpeta raíz de Google Drive", type="warning")
            return
        if btn:
            btn.disable()
        try:
            fid = extraer_folder_id(url_limpia)
            cli = _obtener_drive_client()
            info = cli.verificar_acceso_carpeta(fid)
            arts = cli.listar_articulos_drive(fid)

            RAIZ_DRIVE_CACHE.mkdir(parents=True, exist_ok=True)
            nuevo_mapa = {}
            for a in arts:
                nombre = a["name"]
                nuevo_mapa[nombre] = a
                (RAIZ_DRIVE_CACHE / nombre).mkdir(parents=True, exist_ok=True)

            estado["drive_folder_url"] = url_limpia
            estado["drive_articulos_map"] = nuevo_mapa
            _guardar_config_gui(drive_folder_url=url_limpia, modo_trabajo="drive")

            if lbl_status:
                lbl_status.set_text(f"Drive: {info['name']} ({len(arts)} carpetas)")
            ui.notify(f"Carpeta '{info['name']}' sincronizada ({len(arts)} artículos)", type="positive")
            refrescar_lista()
            if not estado["carpeta_actual"]:
                mostrar_bienvenida()
        except Exception as exc:
            if lbl_status:
                lbl_status.set_text(f"Error: {exc}")
            ui.notify(f"Error conectando con Google Drive: {exc}", type="negative")
        finally:
            if btn:
                btn.enable()

    async def abrir_carpeta(carpeta: Path):
        if estado["modo_trabajo"] == "drive":
            if not estado["drive_articulos_map"] and estado["drive_folder_url"]:
                await asyncio.to_thread(sincronizar_indice_drive, estado["drive_folder_url"], None, None)
            meta_drive = estado["drive_articulos_map"].get(carpeta.name)
            if meta_drive:
                notif = ui.notification(f"Descargando '{carpeta.name}' desde Google Drive...", spinner=True, timeout=None)
                try:
                    cli = _obtener_drive_client()
                    res_sync = await asyncio.to_thread(
                        cli.sincronizar_articulo_bajada,
                        meta_drive["id"],
                        carpeta,
                    )
                    desc = res_sync.get("descargados", 0)
                    omit = res_sync.get("omitidos", 0)
                    if desc > 0:
                        ui.notify(
                            f"Drive actualizado: {desc} archivo(s) nuevo(s)/modificado(s) en {carpeta.name}",
                            type="positive",
                        )
                    else:
                        ui.notify(
                            f"Drive al día ({omit} archivo(s) ya sincronizados)",
                            type="info",
                        )
                except Exception as exc:
                    ui.notify(f"Error descargando '{carpeta.name}' desde Drive: {exc}", type="negative")
                finally:
                    notif.dismiss()

        estado["carpeta_actual"] = carpeta
        refrescar_lista()
        datos_art = precargar_datos_articulo(carpeta, estado["fuente_planilla"])
        renderizar_editor(datos_art, refrescar_lista)

    # =========================================================================
    # VISTA: CIERRE DE NÚMERO (maquetar_fasciculo.py)
    # =========================================================================
    def abrir_cierre_fasciculo():
        estado["carpeta_actual"] = None
        refrescar_lista()
        rev = cargar_config(RAIZ / "revista", obligatorio=False)
        secciones_disp = rev.get("secciones") or SECCIONES
        datos_fasc = leer_fasciculo_yaml()

        articulos_lista: list[dict] = []
        for item in (datos_fasc.get("articulos") or []):
            if isinstance(item, dict):
                articulos_lista.append({
                    "id": str(item.get("id", "")).strip(),
                    "codigo_publicacion": str(item.get("codigo_publicacion", "")).strip(),
                    "seccion": str(item.get("seccion", secciones_disp[0])).strip(),
                })

        panel_trabajo.clear()
        with panel_trabajo:
            with ui.row().classes("w-full items-center justify-between pb-4 mb-5 border-b border-slate-200"):
                with ui.column().classes("gap-0.5"):
                    with ui.row().classes("items-center gap-2"):
                        ui.icon("library_books", size="sm").style("color: #0c99d6;")
                        ui.label("Cierre de Número — Paginación Consecutiva").style("color: #000000;").classes("text-2xl font-bold")
                    ui.label("Configura fasciculo.yaml, ordena los artículos y genera los entregables consolidados.").style("color: #777777;").classes("text-xs")
                with ui.row().classes("gap-2.5 items-center"):
                    spinner_f = ui.spinner(size="md", color="primary").classes("hidden")
                    ui.button(
                        "Guardar fasciculo.yaml",
                        icon="save",
                        on_click=lambda: guardar_fasciculo_yaml(),
                    ).props("outline color=primary no-caps").classes("font-semibold")
                    btn_aud_fasc = ui.button(
                        "Auditar Metadatos",
                        icon="fact_check",
                        on_click=lambda: auditar_fasciculo_ui(),
                    ).props("outline color=teal no-caps").classes("font-semibold")
                    btn_aud_sal = ui.button(
                        "Auditar Salida",
                        icon="verified",
                        on_click=lambda: auditar_salida_ui(),
                    ).props("outline color=indigo no-caps").classes("font-semibold")
                    btn_comp_fasc = ui.button(
                        "Compilar Número Completo",
                        icon="auto_awesome_motion",
                        on_click=lambda: compilar_fasciculo_ui(),
                    ).props("color=secondary unelevated no-caps").classes("font-semibold px-4")

            with ui.grid(columns=5).style("background-color: #f4f6f8; border: 1px solid #d9dfe6;").classes("w-full gap-3 mb-4 p-4 rounded-xl"):
                in_vol = ui.input("Volumen", value=str(datos_fasc.get("volumen", "19"))).props("outlined dense bg-color=white")
                in_num = ui.input("Número", value=str(datos_fasc.get("numero", "3"))).props("outlined dense bg-color=white")
                in_anio = ui.input("Año", value=str(datos_fasc.get("anio", "2026"))).props("outlined dense bg-color=white")
                in_pag_ini = ui.number("Página inicial N°", value=int(datos_fasc.get("pagina_inicial_numero", 7)), format="%.0f").props("outlined dense bg-color=white")
                sel_fmt_fasc = ui.select(
                    options={"": "Según cada YAML", "tradicional": "Forzar tradicional", "moderno": "Forzar moderno"},
                    value="",
                    label="Formato salida",
                ).props("outlined dense bg-color=white")

            chk_act_meta = ui.checkbox(
                "Actualizar automáticamente pagina_inicio, paginas y seccion en los *_metadatos.yaml de cada artículo",
                value=bool(datos_fasc.get("actualizar_metadatos_yaml", True)),
            ).style("color: #000000;").classes("mb-5 text-sm")

            with ui.row().classes("w-full items-center justify-between mb-3"):
                ui.label("Orden de Artículos en el Número").style("color: #000000;").classes("text-base font-bold")
                with ui.row().classes("gap-2"):
                    ui.button(
                        "Detectar carpetas del Vol/Nro",
                        icon="manage_search",
                        on_click=lambda: autocompletar_desde_carpetas(),
                    ).props("outline size=sm color=primary no-caps").classes("font-semibold")
                    ui.button(
                        "+ Agregar fila",
                        icon="add",
                        on_click=lambda: agregar_articulo_vacio(),
                    ).props("outline size=sm color=dark no-caps")

            contenedor_filas = ui.column().classes("w-full gap-2 mb-5")

            def redibujar_filas():
                contenedor_filas.clear()
                with contenedor_filas:
                    if not articulos_lista:
                        ui.label("No hay artículos cargados. Usá 'Detectar carpetas del Vol/Nro' o '+ Agregar fila'.")                            .style("color: #777777;").classes("text-sm italic py-3 px-4 bg-slate-50 rounded-lg border border-dashed border-slate-300 w-full")
                        return

                    for idx, art in enumerate(articulos_lista):
                        with ui.row().classes("w-full items-center gap-2.5 bg-slate-50/70 hover:bg-slate-50 border border-slate-200 rounded-lg p-2.5"):
                            ui.badge(f"#{idx + 1}", color="primary").props("outline").classes("font-mono font-bold")

                            in_id = ui.input("ID OJS", value=art["id"]).props("outlined dense bg-color=white").classes("w-28")
                            in_id.on_value_change(lambda e, i=idx: articulos_lista[i].update({"id": e.value.strip()}))

                            in_cod = ui.input("Código pub.", value=art["codigo_publicacion"]).props("outlined dense bg-color=white").classes("w-36")
                            in_cod.on_value_change(lambda e, i=idx: articulos_lista[i].update({"codigo_publicacion": e.value.strip()}))

                            opc_sec = list(secciones_disp)
                            if art["seccion"] and art["seccion"] not in opc_sec:
                                opc_sec.append(art["seccion"])
                            sel_sec = ui.select(options=opc_sec, value=art["seccion"] or opc_sec[0], label="Sección").props("outlined dense bg-color=white").classes("flex-1")
                            sel_sec.on_value_change(lambda e, i=idx: articulos_lista[i].update({"seccion": e.value}))

                            btn_up = ui.button(icon="arrow_upward", on_click=lambda i=idx: mover_fila(i, -1)).props("flat round dense size=sm color=primary")
                            if idx == 0:
                                btn_up.disable()
                            btn_dn = ui.button(icon="arrow_downward", on_click=lambda i=idx: mover_fila(i, 1)).props("flat round dense size=sm color=primary")
                            if idx == len(articulos_lista) - 1:
                                btn_dn.disable()
                            ui.button(icon="delete", on_click=lambda i=idx: eliminar_fila(i)).props("flat round dense size=sm color=negative")

            def mover_fila(idx: int, delta: int):
                nuevo_idx = idx + delta
                if 0 <= nuevo_idx < len(articulos_lista):
                    articulos_lista[idx], articulos_lista[nuevo_idx] = articulos_lista[nuevo_idx], articulos_lista[idx]
                    redibujar_filas()

            def eliminar_fila(idx: int):
                articulos_lista.pop(idx)
                redibujar_filas()

            def agregar_articulo_vacio():
                sig_num = len(articulos_lista) + 1
                vol_s = in_vol.value.strip().zfill(2) if in_vol.value.strip().isdigit() else "19"
                num_s = in_num.value.strip().zfill(2) if in_num.value.strip().isdigit() else "03"
                articulos_lista.append({
                    "id": "",
                    "codigo_publicacion": f"v{vol_s}n{num_s}a{sig_num:02d}",
                    "seccion": secciones_disp[0],
                })
                redibujar_filas()

            def autocompletar_desde_carpetas():
                detectados = detectar_articulos_para_fasciculo(in_vol.value, in_num.value)
                if not detectados:
                    ui.notify("No se encontraron carpetas para ese Volumen/Número", type="warning")
                    return
                ids_existentes = {a["id"] for a in articulos_lista if a["id"]}
                agregados = 0
                for d in detectados:
                    if d["id"] not in ids_existentes:
                        articulos_lista.append({
                            "id": d["id"],
                            "codigo_publicacion": d["codigo_publicacion"],
                            "seccion": d["seccion"],
                        })
                        agregados += 1
                redibujar_filas()
                ui.notify(f"Se agregaron {agregados} artículos detectados.", type="positive")

            redibujar_filas()

            ui.separator().classes("my-4")
            contenedor_salida_fasc = ui.row().classes("w-full gap-3 mb-3 items-center")
            actualizar_botones_fasciculo(in_vol.value.strip(), in_num.value.strip(), contenedor_salida_fasc)

            ui.label("Registro de cierre de número en vivo").style("color: #777777;").classes("text-xs font-bold uppercase tracking-wider mb-1")
            consola_fasc = ui.log(max_lines=250).style("background-color: #000000; border: 1px solid #333333;").classes("w-full h-56 text-emerald-400 font-mono text-xs p-3 rounded-xl")

            visor_tabla_paginacion = ui.column().classes("w-full mt-4")
            cargar_resumen_paginacion(in_vol.value.strip(), in_num.value.strip(), visor_tabla_paginacion)

            def guardar_fasciculo_yaml():
                arts_limpios = [
                    {
                        "id": str(a["id"]).strip(),
                        "codigo_publicacion": str(a["codigo_publicacion"]).strip(),
                        "seccion": str(a["seccion"]).strip(),
                    }
                    for a in articulos_lista if str(a["id"]).strip()
                ]
                lineas = [
                    "# Configuración del fascículo para paginación consecutiva automática",
                    f'volumen: "{in_vol.value.strip()}"',
                    f'numero: "{in_num.value.strip()}"',
                    f'anio: "{in_anio.value.strip()}"',
                    f"pagina_inicial_numero: {int(in_pag_ini.value or 1)}",
                    f"actualizar_metadatos_yaml: {'true' if chk_act_meta.value else 'false'}",
                    "",
                    "articulos:",
                ]
                for a in arts_limpios:
                    lineas.append(f'  - id: "{a["id"]}"')
                    lineas.append(f'    codigo_publicacion: "{a["codigo_publicacion"]}"')
                    lineas.append(f'    seccion: "{a["seccion"]}"')

                (RAIZ / "fasciculo.yaml").write_text("\n".join(lineas) + "\n", encoding="utf-8")
                ui.notify("fasciculo.yaml guardado correctamente", type="positive")

            async def auditar_fasciculo_ui():
                guardar_fasciculo_yaml()
                btn_aud_fasc.disable()
                btn_comp_fasc.disable()
                spinner_f.classes(remove="hidden")
                consola_fasc.clear()
                consola_fasc.push("▶ Ejecutando auditoría previa de metadatos y secciones...")

                proceso = await asyncio.create_subprocess_exec(
                    sys.executable, "-u", "maquetar_fasciculo.py", ".", "--solo-auditar",
                    cwd=str(RAIZ),
                    env=_env_utf8(),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                )
                while True:
                    linea = await proceso.stdout.readline()
                    if not linea:
                        break
                    consola_fasc.push(linea.decode("utf-8", errors="replace").rstrip())

                rc = await proceso.wait()
                spinner_f.classes(add="hidden")
                btn_aud_fasc.enable()
                btn_comp_fasc.enable()
                if rc == 0:
                    ui.notify("Auditoría aprobada: todos los metadatos y secciones están OK.", type="positive")
                else:
                    ui.notify("Auditoría con alertas: revisá el registro antes de compilar.", type="negative")

            async def auditar_salida_ui():
                guardar_fasciculo_yaml()
                btn_aud_fasc.disable()
                btn_aud_sal.disable()
                btn_comp_fasc.disable()
                spinner_f.classes(remove="hidden")
                consola_fasc.clear()
                consola_fasc.push("▶ Ejecutando auditoría post-compilación de entregables (PDF/HTML/XML/00b)...")

                proceso = await asyncio.create_subprocess_exec(
                    sys.executable, "-u", "maquetar_fasciculo.py", ".", "--solo-auditar-salida",
                    cwd=str(RAIZ),
                    env=_env_utf8(),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                )
                while True:
                    linea = await proceso.stdout.readline()
                    if not linea:
                        break
                    consola_fasc.push(linea.decode("utf-8", errors="replace").rstrip())

                rc = await proceso.wait()
                spinner_f.classes(add="hidden")
                btn_aud_fasc.enable()
                btn_aud_sal.enable()
                btn_comp_fasc.enable()
                if rc == 0:
                    ui.notify("Salida verificada: PDFs, HTMLs, XMLs e índice 00b sin alertas.", type="positive")
                else:
                    ui.notify("Se detectaron alertas en los archivos de salida.", type="negative")

            async def compilar_fasciculo_ui():
                guardar_fasciculo_yaml()
                btn_comp_fasc.disable()
                spinner_f.classes(remove="hidden")
                consola_fasc.clear()
                consola_fasc.push("▶ Iniciando cierre y paginación consecutiva del número...")

                cmd = [sys.executable, "-u", "maquetar_fasciculo.py", "."]
                if sel_fmt_fasc.value:
                    cmd.extend(["--formato", sel_fmt_fasc.value])

                proceso = await asyncio.create_subprocess_exec(
                    *cmd,
                    cwd=str(RAIZ),
                    env=_env_utf8(),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                )

                while True:
                    linea = await proceso.stdout.readline()
                    if not linea:
                        break
                    consola_fasc.push(linea.decode("utf-8", errors="replace").rstrip())

                await proceso.wait()
                btn_comp_fasc.enable()
                spinner_f.classes(add="hidden")

                vol_v = in_vol.value.strip()
                num_v = in_num.value.strip()
                if proceso.returncode == 0:
                    ui.notify("¡Cierre de número completado!", type="positive")
                else:
                    ui.notify("Hubo errores al procesar el número. Revisá el registro.", type="negative")

                actualizar_botones_fasciculo(vol_v, num_v, contenedor_salida_fasc)
                cargar_resumen_paginacion(vol_v, num_v, visor_tabla_paginacion)
                refrescar_lista()

    def buscar_carpeta_salida_fasciculo(vol: str, num: str) -> Path | None:
        posibles = [
            RAIZ / f"salida_v{vol}n{num}",
            RAIZ / f"volumen{vol}_n{num}_salida",
            RAIZ / f"v{vol}n{num}_salida",
        ]
        for p in posibles:
            if p.exists() and p.is_dir():
                return p
        for txt in RAIZ.rglob(f"paginacion_v{vol}n{num}.txt"):
            return txt.parent
        return None

    def actualizar_botones_fasciculo(vol: str, num: str, contenedor):
        contenedor.clear()
        carp_glob = buscar_carpeta_salida_fasciculo(vol, num)
        with contenedor:
            if carp_glob and carp_glob.exists():
                ui.button(
                    f"Abrir carpeta consolidada ({carp_glob.name}/)",
                    icon="folder_open",
                    on_click=lambda p=str(carp_glob): abrir_en_sistema(p),
                ).props("color=positive unelevated no-caps")
                ruta_txt = carp_glob / f"paginacion_v{vol}n{num}.txt"
                if ruta_txt.exists():
                    ui.button(
                        f"Abrir {ruta_txt.name}",
                        icon="description",
                        on_click=lambda p=str(ruta_txt): abrir_en_sistema(p),
                    ).props("outline color=primary no-caps")

    def cargar_resumen_paginacion(vol: str, num: str, contenedor):
        contenedor.clear()
        carp_glob = buscar_carpeta_salida_fasciculo(vol, num)
        if not carp_glob:
            return
        ruta_txt = carp_glob / f"paginacion_v{vol}n{num}.txt"
        if ruta_txt.exists():
            with contenedor:
                with ui.row().style("background-color: #fffbeb; border: 2px solid #fdc42e; color: #000000;").classes("w-full items-start gap-3 p-3.5 mb-3 rounded-xl"):
                    ui.icon("inventory_2", size="sm").style("color: #000000;").classes("mt-0.5")
                    with ui.column().classes("gap-1"):
                        ui.label("Recordatorio de cierre definitivo y archivo histórico").classes("font-bold text-sm")
                        ui.label(
                            f"Cuando des por finalizada esta versión (tras revisar galeradas y errores) y subas el número a OJS, "
                            f"mové las carpetas de artículos de este volumen, fasciculo.yaml y {carp_glob.name}/ "
                            f"a tu carpeta de archivo histórico para dejar limpia la mesa de trabajo del próximo número."
                        ).classes("text-xs leading-relaxed")
                ui.label(f"Tabla de paginación generada ({ruta_txt.name})").style("color: #777777;").classes("text-xs font-bold uppercase tracking-wider mb-1")
                ui.code(ruta_txt.read_text(encoding="utf-8")).classes("w-full text-xs rounded-xl")

    # =========================================================================
    # VISTA: EDITOR DE ARTÍCULO INDIVIDUAL
    # =========================================================================
    def renderizar_editor(datos_art: dict, cb_refrescar):
        carpeta: Path = datos_art["carpeta"]
        id_ojs: str = datos_art["id_ojs"]
        meta: dict = datos_art["meta"]
        secciones_disp: list = datos_art["secciones_disp"]

        panel_trabajo.clear()
        with panel_trabajo:
            with ui.row().classes("w-full items-center justify-between pb-4 mb-4 border-b border-slate-200"):
                with ui.column().classes("gap-0.5"):
                    with ui.row().classes("items-center gap-2"):
                        ui.badge(f"OJS #{id_ojs}", color="primary").classes("font-mono text-xs px-2 py-0.5")
                        ui.label(meta.get("codigo_publicacion", "")).style("color: #777777;").classes("text-sm font-mono font-bold")
                    ui.label(carpeta.name).style("color: #000000;").classes("text-xl font-bold")
                with ui.row().classes("gap-2.5 items-center"):
                    spinner = ui.spinner(size="md", color="primary").classes("hidden")
                    ui.button(
                        "1. Guardar YAML",
                        icon="save",
                        on_click=lambda: guardar_todo(
                            carpeta, id_ojs, inputs_meta, autores_ui, afil_ui, figs_ui, tabs_ui, datos_art
                        ),
                    ).props("outline color=primary no-caps").classes("font-semibold")
                    btn_compilar = ui.button(
                        "2. Compilar (PDF + HTML + XML)",
                        icon="play_arrow",
                        on_click=lambda: compilar_todo(
                            carpeta, id_ojs, inputs_meta, autores_ui, afil_ui, figs_ui, tabs_ui, datos_art,
                            consola_log, contenedor_iframe, contenedor_salidas, tabs, tab_previa,
                            cb_refrescar, btn_compilar, spinner
                        ),
                    ).props("color=secondary unelevated no-caps").classes("font-semibold px-4")

            with ui.tabs().props("align=left active-color=primary indicator-color=primary").classes("w-full border-b border-slate-200") as tabs:
                tab_meta = ui.tab("1. Datos Editoriales", icon="article").props("no-caps")
                tab_autores = ui.tab(f"2. Autores ({len(meta['autores'])}) y Afiliaciones", icon="group").props("no-caps")
                tab_recursos = ui.tab(f"3. Figuras ({len(datos_art['figuras'])}) y Tablas ({len(datos_art['tablas'])})", icon="image").props("no-caps")
                tab_previa = ui.tab("4. Vista Previa y Salidas", icon="preview").props("no-caps")

            inputs_meta = {}
            autores_ui = []
            afil_ui = {}
            figs_ui = {}
            tabs_ui = {}

            with ui.tab_panels(tabs, value=tab_meta).classes("w-full pt-4"):
                with ui.tab_panel(tab_meta).classes("p-0"):
                    with ui.grid(columns=2).classes("w-full gap-4"):
                        sec_val = meta["seccion"] if meta["seccion"] in secciones_disp else secciones_disp[0]
                        inputs_meta["seccion"] = ui.select(options=secciones_disp, value=sec_val, label="Sección").props("outlined dense")
                        inputs_meta["formato"] = ui.select(
                            options=["tradicional", "moderno"],
                            value=meta["formato"] if meta["formato"] in ("tradicional", "moderno") else "tradicional",
                            label="Formato",
                        ).props("outlined dense")
                        inputs_meta["dossier_nombre"] = ui.input(label="Nombre del Dossier", value=meta["dossier_nombre"]).props("outlined dense")
                        inputs_meta["codigo_publicacion"] = ui.input(label="Código de publicación", value=meta["codigo_publicacion"]).props("outlined dense")

                        campos_texto = [
                            ("volumen", "Volumen"),
                            ("numero", "Número"),
                            ("anio", "Año"),
                            ("pagina_inicio", "Página inicial"),
                            ("paginas", "Rango de páginas"),
                            ("doi", "DOI"),
                            ("autor_corto", "Autor corto"),
                            ("titulo_corto", "Título corto"),
                            ("recibido", "Fecha recibido (DD-MM-AAAA)"),
                            ("correcciones", "Fecha correcciones (DD-MM-AAAA)"),
                            ("aceptado", "Fecha aceptado (DD-MM-AAAA)"),
                            ("editor_seccion", "Editor/a de sección"),
                            ("editores_invitados", "Editores invitados"),
                        ]
                        for clave, etiqueta in campos_texto:
                            inputs_meta[clave] = ui.input(label=etiqueta, value=str(meta.get(clave, ""))).props("outlined dense")

                with ui.tab_panel(tab_autores).classes("p-0"):
                    async def abrir_buscador_orcid(in_nom, in_orc, in_afi):
                        nom_buscar = in_nom.value.strip()
                        if not nom_buscar:
                            ui.notify("Escribí primero el nombre completo del autor/a.", type="warning")
                            return
                        af_txt = ""
                        clave_af = in_afi.value.strip()
                        for num_w, txt_w, _ in afil_ui.values():
                            if num_w.value.strip() == clave_af:
                                af_txt = txt_w.value.strip()
                                break

                        dlg = ui.dialog()
                        with dlg, ui.card().style("width: 660px; max-width: 95vw; background-color: #ffffff; color: #0f172a; padding: 20px;"):
                            ui.label(f"Resultados ORCID para: {nom_buscar}").style("color: #0f172a; font-size: 16px; font-weight: 700;")
                            if af_txt:
                                ui.label(f"Afiliación en manuscrito: {af_txt}").style("color: #64748b; font-size: 12px; margin-bottom: 8px;")
                            estado_lbl = ui.label("Consultando registro oficial de ORCID...").style("color: #475569; font-size: 13px; margin: 10px 0;")
                            lista_box = ui.column().style("width: 100%; gap: 8px; max-height: 380px; overflow-y: auto;")
                            with ui.row().style("width: 100%; justify-content: flex-end; margin-top: 12px;"):
                                ui.button("Cerrar", on_click=dlg.close).props("flat no-caps")
                        dlg.open()

                        try:
                            candidatos = await asyncio.to_thread(buscar_orcid_api, nom_buscar, af_txt)
                        except Exception as exc:
                            estado_lbl.text = f"Error al consultar ORCID: {exc}"
                            estado_lbl.style("color: #dc2626; font-size: 13px; margin: 10px 0;")
                            return

                        if not candidatos:
                            estado_lbl.text = "No se encontraron perfiles públicos en ORCID para ese nombre/apellido."
                            estado_lbl.style("color: #b45309; font-size: 13px; margin: 10px 0;")
                            return

                        estado_lbl.text = f"Se encontraron {len(candidatos)} coincidencia(s):"
                        estado_lbl.style("color: #475569; font-size: 12px; margin-bottom: 6px;")
                        with lista_box:
                            for cand in candidatos:
                                with ui.card().props("flat bordered").style("width: 100%; background-color: #f8fafc; color: #0f172a; padding: 12px;"):
                                    with ui.row().style("width: 100%; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: nowrap;"):
                                        with ui.column().style("gap: 2px; flex: 1; min-width: 0;"):
                                            ui.label(str(cand.get("nombre", ""))).style("color: #0f172a; font-size: 14px; font-weight: 700;")
                                            cod_orc = str(cand.get("orcid", ""))
                                            url_orc = str(cand.get("url") or f"https://orcid.org/{cod_orc}")
                                            ui.link(cod_orc, url_orc, new_tab=True).style("color: #0369a1; font-size: 12px; font-family: monospace;")
                                            inst_lbl = str(cand.get("instituciones") or "Sin afiliaciones públicas cargadas en ORCID")
                                            ui.label(inst_lbl).style("color: #475569; font-size: 12px;")
                                        def _aplicar_orcid(val=cod_orc, d=dlg):
                                            in_orc.value = val
                                            d.close()
                                            ui.notify(f"ORCID asignado: {val}", type="positive")
                                        ui.button("Usar", icon="check", on_click=_aplicar_orcid).props("dense unelevated color=primary no-caps")

                    async def abrir_buscador_ror(in_txt, in_ror):
                        txt_buscar = in_txt.value.strip()
                        if not txt_buscar:
                            ui.notify("Escribí primero el texto de la institución.", type="warning")
                            return

                        dlg = ui.dialog()
                        with dlg, ui.card().style("width: 680px; max-width: 95vw; background-color: #ffffff; color: #0f172a; padding: 20px;"):
                            ui.label("Sugerencias oficiales de ROR").style("color: #0f172a; font-size: 16px; font-weight: 700;")
                            ui.label(f"Texto buscado: {txt_buscar}").style("color: #64748b; font-size: 12px; margin-bottom: 8px;")
                            estado_lbl = ui.label("Consultando API oficial de ROR...").style("color: #475569; font-size: 13px; margin: 10px 0;")
                            lista_box = ui.column().style("width: 100%; gap: 8px; max-height: 380px; overflow-y: auto;")
                            with ui.row().style("width: 100%; justify-content: flex-end; margin-top: 12px;"):
                                ui.button("Cerrar", on_click=dlg.close).props("flat no-caps")
                        dlg.open()

                        try:
                            candidatos = await asyncio.to_thread(buscar_ror_api, txt_buscar)
                        except Exception as exc:
                            estado_lbl.text = f"Error al consultar ROR: {exc}"
                            estado_lbl.style("color: #dc2626; font-size: 13px; margin: 10px 0;")
                            return

                        if not candidatos:
                            estado_lbl.text = "No se encontraron coincidencias en ROR para ese texto."
                            estado_lbl.style("color: #b45309; font-size: 13px; margin: 10px 0;")
                            return

                        estado_lbl.text = f"Se encontraron {len(candidatos)} sugerencia(s):"
                        estado_lbl.style("color: #475569; font-size: 12px; margin-bottom: 6px;")
                        with lista_box:
                            for cand in candidatos:
                                bg_card = "#f0fdf4" if cand.get("elegido") else "#f8fafc"
                                borde_card = "1px solid #86efac" if cand.get("elegido") else "1px solid #e2e8f0"
                                with ui.card().props("flat bordered").style(f"width: 100%; background-color: {bg_card}; border: {borde_card}; color: #0f172a; padding: 12px;"):
                                    with ui.row().style("width: 100%; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: nowrap;"):
                                        with ui.column().style("gap: 2px; flex: 1; min-width: 0;"):
                                            titulo_org = str(cand.get("nombre", ""))
                                            if cand.get("pais"):
                                                titulo_org += f" ({cand['pais']})"
                                            if cand.get("confianza"):
                                                titulo_org += f" — coincidencia {cand['confianza']}"
                                            ui.label(titulo_org).style("color: #0f172a; font-size: 14px; font-weight: 700;")
                                            cod_ror = str(cand.get("ror", ""))
                                            url_ror = str(cand.get("url") or f"https://ror.org/{cod_ror}")
                                            ui.link(cod_ror, url_ror, new_tab=True).style("color: #0369a1; font-size: 12px; font-family: monospace;")
                                        def _usar_ror(val=cod_ror, d=dlg):
                                            in_ror.value = val
                                            d.close()
                                            ui.notify(f"ROR asignado: {val}", type="positive")
                                        def _agregar_ror(val=cod_ror, d=dlg):
                                            actual = in_ror.value.strip()
                                            if val not in actual:
                                                in_ror.value = f"{actual}, {val}" if actual else val
                                            d.close()
                                            ui.notify(f"ROR agregado: {val}", type="positive")
                                        with ui.row().style("gap: 6px; flex-shrink: 0;"):
                                            ui.button("Usar", icon="check", on_click=_usar_ror).props("dense unelevated color=primary no-caps")
                                            ui.button("+ Sumar", on_click=_agregar_ror).props("dense outline color=primary no-caps").tooltip("Agregar junto a otro ROR")

                    ui.label("Autores/as").style("color: #000000;").classes("text-sm font-bold mb-2")
                    cont_autores = ui.column().classes("w-full gap-2 mb-3")

                    def agregar_fila_autor(nombre="", orcid="", afil="1"):
                        with cont_autores:
                            with ui.row().classes("w-full items-center gap-2 bg-slate-50 p-2 rounded-lg border border-slate-200") as fila:
                                in_nom = ui.input("Nombre completo", value=nombre).props("outlined dense bg-color=white").classes("w-2/5")
                                in_orc = ui.input("ORCID", value=orcid).props("outlined dense bg-color=white").classes("w-1/3")
                                in_afi = ui.input("N° Afiliación", value=str(afil)).props("outlined dense bg-color=white").classes("w-24")
                                _uri_orcid = _cargar_svg_data_uri("orcid")
                                with ui.button(
                                    on_click=lambda n=in_nom, o=in_orc, a=in_afi: abrir_buscador_orcid(n, o, a),
                                ).props("outline dense no-caps").classes("px-2.5 bg-white border-slate-300 text-slate-700 hover:bg-slate-100").tooltip("Buscar ORCID en registro oficial"):
                                    if _uri_orcid:
                                        ui.image(_uri_orcid).classes("w-4 h-4 mr-1.5")
                                    ui.label("Buscar").classes("text-xs font-medium")
                                ui.button(
                                    icon="delete",
                                    on_click=lambda f=fila, it=(in_nom, in_orc, in_afi): (cont_autores.remove(f), autores_ui.remove(it)),
                                ).props("flat round color=negative dense")
                                autores_ui.append((in_nom, in_orc, in_afi))

                    for aut in meta["autores"]:
                        agregar_fila_autor(aut.get("nombre", ""), aut.get("orcid", ""), aut.get("afiliacion", "1"))

                    ui.button("+ Agregar Autor", on_click=lambda: agregar_fila_autor()).props("outline size=sm color=primary no-caps").classes("mb-6")
                    ui.separator()

                    ui.label("Afiliaciones Institucionales").style("color: #000000;").classes("text-sm font-bold mt-4 mb-2")
                    cont_afil = ui.column().classes("w-full gap-2")

                    def agregar_fila_afil(num="", texto="", ror=""):
                        with cont_afil:
                            with ui.row().classes("w-full items-center gap-2 bg-slate-50 p-2 rounded-lg border border-slate-200") as fila:
                                in_num = ui.input("N°", value=str(num)).props("outlined dense bg-color=white").classes("w-16")
                                in_txt = ui.input("Institución, País, Email", value=texto).props("outlined dense bg-color=white").classes("flex-1")
                                in_ror = ui.input("ROR", value=ror).props("outlined dense bg-color=white").classes("w-56")
                                _uri_ror = _cargar_svg_data_uri("ror")
                                with ui.button(
                                    on_click=lambda t=in_txt, r=in_ror: abrir_buscador_ror(t, r),
                                ).props("outline dense no-caps").classes("px-2.5 bg-white border-slate-300 text-slate-700 hover:bg-slate-100").tooltip("Buscar ROR oficial de la institución"):
                                    if _uri_ror:
                                        ui.image(_uri_ror).classes("w-4 h-4 mr-1.5")
                                    ui.label("Buscar").classes("text-xs font-medium")
                                ui.button(
                                    icon="delete",
                                    on_click=lambda f=fila, k=id(in_num): (cont_afil.remove(f), afil_ui.pop(k, None)),
                                ).props("flat round color=negative dense")
                                afil_ui[id(in_num)] = (in_num, in_txt, in_ror)

                    for k, v in meta["afiliaciones"].items():
                        agregar_fila_afil(k, v.get("texto", ""), v.get("ror", ""))

                    ui.button("+ Agregar Afiliación", on_click=lambda: agregar_fila_afil(str(len(afil_ui) + 1))).props("outline size=sm color=primary no-caps").classes("mt-2")

                with ui.tab_panel(tab_recursos).classes("p-0"):
                    ui.label("Figuras detectadas").style("color: #000000;").classes("text-sm font-bold mb-2")
                    if not datos_art["figuras"]:
                        ui.label("Este artículo no contiene figuras registradas.").style("color: #777777;").classes("text-xs italic mb-3")
                    opciones_img = [""] + datos_art["imgs_disp"]
                    for nf, info_f in datos_art["figuras"].items():
                        arch_actual = info_f.get("archivo", "")
                        if arch_actual and arch_actual not in opciones_img:
                            opciones_img.append(arch_actual)
                        with ui.row().classes("w-full items-center gap-3 mb-2 bg-slate-50 p-2.5 rounded-lg border border-slate-200"):
                            ui.badge(f"Figura {nf}", color="primary").classes("px-2.5 py-1")
                            sel_arch = ui.select(options=opciones_img, value=arch_actual, label="Archivo").props("outlined dense bg-color=white").classes("w-1/2")
                            sel_ancho = ui.select(
                                options=["columna", "completo"],
                                value=info_f.get("ancho", "columna") if info_f.get("ancho") in ("columna", "completo") else "columna",
                                label="Ancho",
                            ).props("outlined dense bg-color=white").classes("w-1/4")
                            figs_ui[nf] = (sel_arch, sel_ancho)

                    ui.separator().classes("my-4")
                    ui.label("Tablas detectadas").style("color: #000000;").classes("text-sm font-bold mb-2")
                    if not datos_art["tablas"]:
                        ui.label("Este artículo no contiene tablas externas registradas.").style("color: #777777;").classes("text-xs italic")
                    opciones_tab = [""] + datos_art["tabs_disp"]
                    for nt, info_t in datos_art["tablas"].items():
                        arch_t = info_t.get("archivo", "")
                        if arch_t and arch_t not in opciones_tab:
                            opciones_tab.append(arch_t)
                        with ui.row().classes("w-full items-center gap-3 mb-2 bg-slate-50 p-2.5 rounded-lg border border-slate-200"):
                            ui.badge(f"Tabla {nt}", color="secondary").classes("px-2.5 py-1")
                            sel_arch_t = ui.select(options=opciones_tab, value=arch_t, label="Archivo").props("outlined dense bg-color=white").classes("w-2/3")
                            tabs_ui[nt] = sel_arch_t

                with ui.tab_panel(tab_previa).classes("p-0"):
                    contenedor_salidas = ui.row().classes("w-full gap-3 mb-4 flex-wrap")
                    actualizar_botones_salida(carpeta, contenedor_salidas)

                    ui.label("Registro de compilación en vivo").style("color: #777777;").classes("text-xs font-bold uppercase tracking-wider mb-1")
                    consola_log = ui.log(max_lines=150).style("background-color: #000000; border: 1px solid #333333;").classes("w-full h-40 text-emerald-400 font-mono text-xs p-3 rounded-xl")

                    async def generar_pdf_a_2b_desde_gui():
                        ruta_pdf_base = buscar_archivo_salida(carpeta, "pdf")
                        if not ruta_pdf_base or not ruta_pdf_base.exists():
                            ui.notify("Primero generá el PDF común compilando el artículo.", type="warning")
                            consola_log.push("[!] PDF/A-2b omitido: no se encontró el PDF común en salida/.")
                            return

                        btn_pdfa.disable()
                        consola_log.push(f"▶ Generando PDF/A-2b desde {ruta_pdf_base.name} (conservando PDF común intacto)...")
                        one_liner = (
                            f"from pathlib import Path; "
                            f"from pdfa_rma import convertir_a_pdfa_2b as generar_pdf_a_2b; "
                            f"salida = generar_pdf_a_2b(Path({repr(str(ruta_pdf_base))})); "
                            f"print(f'✅ PDF/A-2b generado: {{salida.name}}')"
                        )
                        proc_pdfa = await asyncio.create_subprocess_exec(
                            sys.executable, "-u", "-c", one_liner,
                            cwd=str(RAIZ),
                            env=_env_utf8(),
                            stdout=asyncio.subprocess.PIPE,
                            stderr=asyncio.subprocess.STDOUT,
                        )
                        while True:
                            ln = await proc_pdfa.stdout.readline()
                            if not ln:
                                break
                            consola_log.push(ln.decode("utf-8", errors="replace").rstrip())
                        await proc_pdfa.wait()
                        btn_pdfa.enable()
                        if proc_pdfa.returncode == 0:
                            ui.notify("PDF/A-2b generado junto al PDF común.", type="positive")
                            actualizar_botones_salida(carpeta, contenedor_salidas)
                        else:
                            ui.notify("No se pudo generar PDF/A-2b; el PDF común sigue intacto.", type="negative")

                    with ui.row().classes("w-full items-center justify-between mt-2 mb-1"):
                        ui.label("Archivo de preservación (opcional)").style("color: #777777;").classes("text-xs font-bold uppercase tracking-wider")
                        btn_pdfa = ui.button(
                            "Generar PDF/A-2b",
                            icon="picture_as_pdf",
                            on_click=generar_pdf_a_2b_desde_gui,
                        ).props("outline dense")

                    ui.label("Vista Previa Web OJS (HTML)").style("color: #777777;").classes("text-xs font-bold uppercase tracking-wider mt-4 mb-1")
                    contenedor_iframe = ui.column().classes("w-full")
                    cargar_iframe_previa(carpeta, contenedor_iframe)

    def guardar_todo(carpeta: Path, id_ojs: str, inputs_meta, autores_ui, afil_ui, figs_ui, tabs_ui, datos_art):
        autores_final = []
        for in_nom, in_orc, in_afi in autores_ui:
            nom = in_nom.value.strip()
            if not nom:
                continue
            orcid_norm, _ = normalizar_orcid(in_orc.value.strip())
            orcid_cod = re.sub(r"^https?://orcid\.org/", "", orcid_norm).strip("/")
            autores_final.append({"nombre": nom, "orcid": orcid_cod, "afiliacion": in_afi.value.strip() or "1"})
        if not autores_final:
            autores_final = [{"nombre": "", "orcid": "", "afiliacion": "1"}]

        afil_final = {}
        for in_num, in_txt, in_ror in afil_ui.values():
            clave = in_num.value.strip()
            if not clave:
                continue
            pares_ror = normalizar_rors(in_ror.value.strip())
            ror_norm = ", ".join(re.sub(r"^https?://ror\.org/", "", r[0]).strip("/") for r in pares_ror) if pares_ror else ""
            afil_final[clave] = {"texto": in_txt.value.strip(), "ror": ror_norm}

        meta_out = {clave: widget.value for clave, widget in inputs_meta.items()}
        meta_out["autores"] = autores_final
        meta_out["afiliaciones"] = afil_final

        (carpeta / f"{id_ojs}_metadatos.yaml").write_text(
            "# Metadatos editoriales del envío OJS\n" + _yaml_dump_limpio(meta_out), encoding="utf-8"
        )

        figs_out = dict(datos_art["figuras"])
        for nf, (sel_arch, sel_ancho) in figs_ui.items():
            entry = dict(figs_out.get(nf) or {})
            if sel_arch.value:
                entry["archivo"] = sel_arch.value
            entry["ancho"] = sel_ancho.value
            figs_out[nf] = entry

        tabs_out = dict(datos_art["tablas"])
        for nt, sel_arch_t in tabs_ui.items():
            entry = dict(tabs_out.get(nt) or {})
            if sel_arch_t.value:
                entry["archivo"] = sel_arch_t.value
            tabs_out[nt] = entry

        (carpeta / f"{id_ojs}_recursos.yaml").write_text(
            _yaml_dump_limpio({"figuras": figs_out, "tablas": tabs_out}), encoding="utf-8"
        )
        ui.notify("YAML guardados", type="positive")

    async def compilar_todo(
        carpeta: Path, id_ojs: str, inputs_meta, autores_ui, afil_ui, figs_ui, tabs_ui, datos_art,
        consola_log, contenedor_iframe, contenedor_salidas, tabs, tab_previa, cb_refrescar,
        btn_compilar, spinner
    ):
        guardar_todo(carpeta, id_ojs, inputs_meta, autores_ui, afil_ui, figs_ui, tabs_ui, datos_art)
        tabs.set_value(tab_previa)
        btn_compilar.disable()
        spinner.classes(remove="hidden")
        consola_log.clear()
        consola_log.push(f"▶ Ejecutando compilación aislada para {id_ojs}...")

        codigo_one_liner = (
            f"from pathlib import Path; "
            f"from maquetar_rma import compilar_articulo; "
            f"compilar_articulo(Path({repr(str(carpeta))}), {repr(id_ojs)})"
        )
        proceso = await asyncio.create_subprocess_exec(
            sys.executable, "-u", "-c", codigo_one_liner,
            cwd=str(RAIZ),
            env=_env_utf8(),
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.STDOUT,
        )

        while True:
            linea = await proceso.stdout.readline()
            if not linea:
                break
            consola_log.push(linea.decode("utf-8", errors="replace").rstrip())

        await proceso.wait()
        btn_compilar.enable()
        spinner.classes(add="hidden")

        if proceso.returncode == 0:
            if estado["modo_trabajo"] == "drive":
                consola_log.push(f"✔ Maquetas generadas localmente en: {carpeta / 'salida'}")
            ui.notify("¡Maquetas generadas en salida/!", type="positive")
        else:
            ui.notify("Error en compilación. Revisá el registro.", type="negative")

        cargar_iframe_previa(carpeta, contenedor_iframe)
        actualizar_botones_salida(carpeta, contenedor_salidas)
        cb_refrescar()

    def cargar_iframe_previa(carpeta: Path, contenedor_iframe):
        contenedor_iframe.clear()
        ruta_html = buscar_archivo_salida(carpeta, "html")
        with contenedor_iframe:
            if ruta_html and ruta_html.exists():
                rel_path = ruta_html.relative_to(RAIZ).as_posix()
                url_estatica = f"/archivos/{rel_path}?t={int(ruta_html.stat().st_mtime)}"
                ui.element("iframe").props(f'src="{url_estatica}"').classes("w-full h-[500px] border border-slate-300 rounded-xl bg-white shadow-inner")
            else:
                ui.label("Todavía no se generó el archivo HTML en salida/.").style("color: #777777;").classes("text-sm italic py-4")

    def actualizar_botones_salida(carpeta: Path, contenedor):
        contenedor.clear()
        carp_salida = carpeta / "salida"
        with contenedor:
            for ext, etiqueta in [("pdf", "Galerada PDF"), ("html", "Web OJS (HTML)"), ("xml", "JATS XML")]:
                archivo = buscar_archivo_salida(carpeta, ext)
                if archivo and archivo.exists():
                    ui.button(
                        f"Abrir {etiqueta}",
                        icon="open_in_new",
                        on_click=lambda p=str(archivo): abrir_en_sistema(p),
                    ).props("color=positive unelevated no-caps").tooltip(archivo.name)
                else:
                    ui.button(f"{etiqueta} (Pendiente)").props("disabled no-caps")

            if carp_salida.exists():
                ui.button(
                    "Abrir carpeta salida/",
                    icon="folder_open",
                    on_click=lambda p=str(carp_salida): abrir_en_sistema(p),
                ).props("outline color=primary no-caps")


favicon_path = str(RUTA_LOGO_COLCHIQUI) if RUTA_LOGO_COLCHIQUI.exists() else (str(RUTA_LOGO) if RUTA_LOGO.exists() else None)
ui.run(title=f"{NOMBRE_APP} {VERSION_APP} · Maquetador Editorial RMA", port=8080, reload=False, favicon=favicon_path)
