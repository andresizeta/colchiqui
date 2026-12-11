#!/usr/bin/env python3
# Copyright (C) 2026 Andrés Darío Izeta (IDACOR - CONICET / Universidad Nacional de Córdoba)
# ORCID: https://orcid.org/0000-0002-7209-2683
# Licencia: GNU General Public License v3.0 o posterior (GPL-3.0-or-later)
"""
Compilador de Número / Fascículo Completo - Revista del Museo de Antropología (RMA)
Busca automáticamente cada artículo en su subcarpeta (ej. volumen19_n3_54854/),
asigna números de página consecutivos, sincroniza los YAML y reúne todos los PDF,
HTML y XML finales en una carpeta consolidada.

Uso:
  .venv/bin/python maquetar_fasciculo.py .
  .venv/bin/python maquetar_fasciculo.py . --formato tradicional
"""

import shutil
import sys
from pathlib import Path
from maquetar_rma import cargar_config, compilar_articulo
from preliminares_revista import generar_00b


def _resolver_carpeta_articulo(raiz: Path, art_id: str, carpeta_explicit: str = "") -> Path:
    if carpeta_explicit:
        cand = Path(carpeta_explicit)
        cand = cand.resolve() if cand.is_absolute() else (raiz / cand).resolve()
        if (cand / f"{art_id}_manuscrito.docx").exists():
            return cand

    # 1. ¿Está directamente en la carpeta raíz?
    if (raiz / f"{art_id}_manuscrito.docx").exists():
        return raiz

    # 2. Buscar en raiz y en drive_cache (subcarpetas tipo volumen19_n3_54854, *_54854, etc.)
    bases_busqueda = [raiz]
    if (raiz / "drive_cache").is_dir():
        bases_busqueda.append(raiz / "drive_cache")

    for base in bases_busqueda:
        for sub in sorted(base.iterdir()):
            if not sub.is_dir() or sub.name.startswith("."):
                continue
            if sub.name == art_id or sub.name.endswith(f"_{art_id}") or sub.name.endswith(f"-{art_id}"):
                if (sub / f"{art_id}_manuscrito.docx").exists():
                    return sub.resolve()

    for base in bases_busqueda:
        for sub in sorted(base.iterdir()):
            if sub.is_dir() and not sub.name.startswith("."):
                if (sub / f"{art_id}_manuscrito.docx").exists():
                    return sub.resolve()

    if False:
      for sub in sorted(raiz.iterdir()):
        if not sub.is_dir() or sub.name.startswith("."):
            continue
        if sub.name == art_id or sub.name.endswith(f"_{art_id}") or sub.name.endswith(f"-{art_id}"):
            if (sub / f"{art_id}_manuscrito.docx").exists():
                return sub.resolve()

    # 3. Cualquier subcarpeta directa que contenga {art_id}_manuscrito.docx
    for sub in sorted(raiz.iterdir()):
        if sub.is_dir() and not sub.name.startswith("."):
            if (sub / f"{art_id}_manuscrito.docx").exists():
                return sub.resolve()

    raise FileNotFoundError(
        f"No se encontró '{art_id}_manuscrito.docx' en {raiz} ni en subcarpetas tipo '*_{art_id}'."
    )



def auditar_metadatos_fasciculo(raiz: Path, cfg: dict | None = None, estricto: bool = True) -> list[str]:
    """Valida metadatos, secciones, dossiers y archivos antes de compilar el fascículo."""
    import yaml

    if cfg is None:
        cfg = cargar_config(raiz / "fasciculo", obligatorio=True)

    articulos = cfg.get("articulos", [])
    if not articulos:
        raise ValueError(f"No hay artículos definidos en {raiz / 'fasciculo.yaml'}")


    print("=== Auditoría previa de metadatos y secciones ===")
    alertas_totales: list[str] = []
    prev_sec_key = None
    secciones_vistas = set()
    ids_vistos = set()

    for idx, item in enumerate(articulos, start=1):
        if isinstance(item, dict):
            art_id = str(item.get("id") or item.get("id_ojs") or "").strip()
            carp_exp = str(item.get("carpeta", "")).strip()
            f_sec = str(item.get("seccion") or "").strip()
            f_dos = str(item.get("dossier_nombre") or "").strip()
            f_cod = str(item.get("codigo_publicacion") or "").strip()
        else:
            art_id = str(item).strip()
            carp_exp = ""
            f_sec = f_dos = f_cod = ""

        alertas_art: list[str] = []
        if not art_id:
            alertas_totales.append(f"Fila #{idx}: ID vacío en fasciculo.yaml")
            continue
        if art_id in ids_vistos:
            alertas_art.append("ID duplicado en fasciculo.yaml")
        ids_vistos.add(art_id)

        try:
            carpeta_art = _resolver_carpeta_articulo(raiz, art_id, carp_exp)
        except FileNotFoundError as exc:
            alertas_totales.append(f"[{art_id}] {exc}")
            continue

        yaml_meta = carpeta_art / f"{art_id}_metadatos.yaml"
        if not yaml_meta.exists():
            alertas_totales.append(f"[{art_id}] Falta {yaml_meta.name} en {carpeta_art.name}")
            continue

        d = yaml.safe_load(yaml_meta.read_text(encoding="utf-8")) or {}
        cod = str(d.get("codigo_publicacion") or f_cod or "?").strip()
        sec = str(d.get("seccion") or "").strip()
        dos = str(d.get("dossier_nombre") or "").strip()

        if f_cod and cod and f_cod != cod:
            alertas_art.append(f"codigo_publicacion distinto: fasciculo='{f_cod}' vs YAML='{cod}'")
        if f_sec and f_sec != sec:
            alertas_art.append(f"seccion distinta: fasciculo='{f_sec}' vs YAML='{sec}'")
        if f_dos and f_dos != dos:
            alertas_art.append(f"dossier_nombre distinto: fasciculo='{f_dos}' vs YAML='{dos}'")

        if not sec:
            alertas_art.append("SIN seccion definida")
        if sec.lower() == "dossier" and not dos:
            alertas_art.append("seccion='Dossier' pero dossier_nombre está vacío")
        if sec.lower() != "dossier" and dos:
            alertas_art.append(f"tiene dossier_nombre='{dos}' pero seccion='{sec}'")

        sec_key = (sec, dos)
        if sec_key != prev_sec_key:
            if sec_key in secciones_vistas:
                etiq = f"{sec} — {dos}" if dos else sec
                alertas_art.append(f"sección/dossier no contiguo o partido ('{etiq}')")
            secciones_vistas.add(sec_key)
            prev_sec_key = sec_key

        for campo in ("doi", "autor_corto", "titulo_corto", "recibido", "aceptado", "autores", "afiliaciones"):
            if not d.get(campo):
                alertas_art.append(f"falta campo obligatorio '{campo}'")

        if alertas_art:
            for a in alertas_art:
                msg = f"[{cod} | ID {art_id}] {a}"
                alertas_totales.append(msg)
                print(f"  [ALERTA] {msg}")

    if alertas_totales:
        print(f"\n[ERROR DE AUDITORÍA] Se detectaron {len(alertas_totales)} problema(s) en {len(articulos)} artículos.")
        if estricto:
            raise ValueError(
                f"Auditoría previa fallida ({len(alertas_totales)} alertas). "
                "Corregí los metadatos/secciones antes de compilar (o usá --forzar)."
            )
    else:
        print(f"[OK] Auditoría aprobada: {len(articulos)} artículos verificados sin alertas.\n")

    return alertas_totales




def aplicar_page_labels_pdf(pdf_path: Path, pagina_inicio: int) -> None:
    """Inyecta /PageLabels en el PDF para que los visores muestren el número real de página."""
    try:
        from pypdf import PdfReader, PdfWriter
        from pypdf.generic import ArrayObject, DictionaryObject, NameObject, NumberObject
    except ImportError:
        return
    if not pdf_path.exists():
        return
    reader = PdfReader(str(pdf_path))
    writer = PdfWriter()
    writer.append(reader)
    writer._root_object[NameObject("/PageLabels")] = DictionaryObject({
        NameObject("/Nums"): ArrayObject([
            NumberObject(0),
            DictionaryObject({
                NameObject("/S"): NameObject("/D"),
                NameObject("/St"): NumberObject(int(pagina_inicio)),
            }),
        ])
    })
    tmp_pdf = pdf_path.with_suffix(".pl.tmp.pdf")
    with open(tmp_pdf, "wb") as f:
        writer.write(f)
    tmp_pdf.replace(pdf_path)


def auditar_salida_fasciculo(raiz: Path, cfg: dict | None = None, estricto: bool = True) -> list[str]:
    """Valida entregables en salida_vXnY: PDF/HTML/XML, continuidad real de paginación, DOI y 00b."""
    import re
    import subprocess
    import xml.etree.ElementTree as ET
    import yaml

    if cfg is None:
        cfg = cargar_config(raiz / "fasciculo", obligatorio=True)

    vol = str(cfg.get("volumen", "")).strip()
    num = str(cfg.get("numero", "")).strip()
    salida = raiz / f"salida_v{vol}n{num}"
    if not salida.exists():
        raise FileNotFoundError(f"No existe la carpeta de salida: {salida}")

    articulos = cfg.get("articulos", [])
    print(f"=== Auditoría post-compilación de entregables ({salida.name}) ===")
    alertas: list[str] = []
    patron_basura = re.compile(r"(\ufffd|\[object |^\s*(?:None|NaN)\s*$|&amp;amp;|</?(?:p|div|span|br|em|strong|sup|sub|table|tr|td|a|img)\b)", flags=re.I | re.M)

    # 1. Índice 00b
    pdf_00b = salida / f"v{vol}n{num}a00b.pdf"
    texto_00b = ""
    if not pdf_00b.exists():
        alertas.append(f"[00b] Falta {pdf_00b.name}")
    else:
        info00 = subprocess.check_output(["pdfinfo", str(pdf_00b)], text=True)
        pags00 = int([l.split(":")[1] for l in info00.splitlines() if l.startswith("Pages:")][0])
        if pags00 != 2:
            alertas.append(f"[00b] {pdf_00b.name} tiene {pags00} páginas (se esperaban 2)")
        texto_00b = subprocess.check_output(["pdftotext", str(pdf_00b), "-"], text=True)

    # 2. Cada artículo
    pag_esp = int(cfg.get("pagina_inicial_numero", 5))
    for item in articulos:
        art_id = str(item.get("id") or item.get("id_ojs") or "").strip()
        cod = str(item.get("codigo_publicacion") or "").strip()
        carp_exp = str(item.get("carpeta", "")).strip()

        doi_esp = ""
        try:
            c_art = _resolver_carpeta_articulo(raiz, art_id, carp_exp)
            ym = c_art / f"{art_id}_metadatos.yaml"
            if ym.exists():
                meta = yaml.safe_load(ym.read_text(encoding="utf-8")) or {}
                doi_esp = re.sub(r"^https?://(dx\.)?doi\.org/", "", str(meta.get("doi") or "").strip(), flags=re.I)
        except Exception:
            pass

        f_pdf = salida / f"{cod}.pdf"
        f_htm = salida / f"{cod}.html"
        f_xml = salida / f"{cod}.xml"

        for fp, min_kb in ((f_pdf, 35), (f_htm, 10), (f_xml, 4)):
            if not fp.exists():
                alertas.append(f"[{cod}] Falta {fp.name}")
            elif fp.stat().st_size < min_kb * 1024:
                alertas.append(f"[{cod}] {fp.name} muy liviano ({fp.stat().st_size // 1024} KB)")

        fin_esp = None
        if f_pdf.exists():
            info = subprocess.check_output(["pdfinfo", str(f_pdf)], text=True)
            npags = int([l.split(":")[1] for l in info.splitlines() if l.startswith("Pages:")][0])
            fin_esp = pag_esp + npags - 1

            txt_p1 = subprocess.check_output(["pdftotext", "-f", "1", "-l", "1", str(f_pdf), "-"], text=True)
            txt_pn = subprocess.check_output(["pdftotext", "-f", str(npags), "-l", str(npags), str(f_pdf), "-"], text=True)
            txt_all = subprocess.check_output(["pdftotext", str(f_pdf), "-"], text=True)

            if str(pag_esp) not in txt_p1:
                alertas.append(f"[{cod}] Página inicial ({pag_esp}) no detectada en pág. 1 del PDF")
            if str(fin_esp) not in txt_pn:
                alertas.append(f"[{cod}] Página final ({fin_esp}) no detectada en última pág. del PDF")
            if texto_00b:
                r1 = f"{pag_esp}-{fin_esp}" if pag_esp != fin_esp else f"{pag_esp}"
                r2 = f"{pag_esp}–{fin_esp}" if pag_esp != fin_esp else f"{pag_esp}"
                if r1 not in texto_00b and r2 not in texto_00b:
                    alertas.append(f"[{cod}] Rango '{r1}' no figura en {pdf_00b.name}")
            mb = patron_basura.search(txt_all)
            if mb:
                alertas.append(f"[{cod}] Texto/etiqueta cruda detectada en PDF: '{mb.group(0)}'")

        if f_htm.exists():
            htm_txt = f_htm.read_text(encoding="utf-8", errors="replace")
            imgs_rotas = re.findall(r'<img[^>]+src=["\'](?!data:image/)([^"\']+)["\']', htm_txt, flags=re.I)
            if imgs_rotas:
                alertas.append(f"[{cod}] HTML con {len(imgs_rotas)} imagen(es) sin embeber en Base64")

        if f_xml.exists():
            try:
                root = ET.fromstring(f_xml.read_text(encoding="utf-8"))
                fp_xml = (root.findtext(".//fpage") or "").strip()
                lp_xml = (root.findtext(".//lpage") or "").strip()
                doi_xml = ""
                for aid in root.findall(".//article-id"):
                    if aid.attrib.get("pub-id-type") == "doi":
                        doi_xml = re.sub(r"^https?://(dx\.)?doi\.org/", "", (aid.text or "").strip(), flags=re.I)
                if doi_esp and doi_xml != doi_esp:
                    alertas.append(f"[{cod}] DOI XML ('{doi_xml}') != YAML ('{doi_esp}')")
                if fin_esp is not None and (fp_xml != str(pag_esp) or lp_xml != str(fin_esp)):
                    alertas.append(f"[{cod}] XML fpage/lpage ({fp_xml}-{lp_xml}) != PDF ({pag_esp}-{fin_esp})")
            except ET.ParseError as exc:
                alertas.append(f"[{cod}] XML mal formado: {exc}")

        if fin_esp is not None:
            pag_esp = fin_esp + 1

    if alertas:
        for a in alertas:
            print(f"  [ALERTA SALIDA] {a}")
        print(f"\n[ERROR POST-AUDITORÍA] {len(alertas)} alerta(s) en {salida.name}.")
        if estricto:
            raise ValueError(f"Auditoría de salida fallida ({len(alertas)} alertas).")
    else:
        print(f"[OK] Post-auditoría aprobada: {len(articulos)} artículos verificados (PDF + HTML + XML + 00b, pp. {cfg.get('pagina_inicial_numero', 5)}–{pag_esp - 1}).\n")
    return alertas


def procesar_fasciculo(carpeta_str: str = ".", formato_cli: str | None = None, solo_auditar: bool = False, solo_auditar_salida: bool = False, forzar: bool = False):
    raiz = Path(carpeta_str).resolve()
    cfg = cargar_config(raiz / "fasciculo", obligatorio=True)

    volumen = str(cfg.get("volumen", "")).strip()
    numero = str(cfg.get("numero", "")).strip()
    anio = str(cfg.get("anio", "")).strip()
    formato_fasc = formato_cli or (str(cfg.get("formato", "")).strip().lower() or None)
    cursor_pagina = int(cfg.get("pagina_inicial_numero", 1))
    actualizar_yaml = bool(cfg.get("actualizar_metadatos_yaml", True))

    articulos = cfg.get("articulos", [])
    if not articulos:
        raise ValueError(f"No hay artículos definidos en {raiz / 'fasciculo.yaml'}")

    auditar_metadatos_fasciculo(raiz, cfg=cfg, estricto=not forzar)
    if solo_auditar:
        return
    if solo_auditar_salida:
        auditar_salida_fasciculo(raiz, cfg=cfg, estricto=not forzar)
        return

    print(f"=== Compilando fascículo Vol. {volumen} N.º {numero} ({anio}) ===")
    if formato_fasc:
        print(f"Perfil de diseño aplicado: {formato_fasc.upper()}")
    print(f"Página inicial del bloque de artículos: {cursor_pagina}\n")

    carpeta_salida_global = raiz / f"salida_v{volumen}n{numero}"
    carpeta_salida_global.mkdir(parents=True, exist_ok=True)

    resumen = []
    errores = []

    for item in articulos:
        if isinstance(item, dict):
            art_id = str(item.get("id") or item.get("id_ojs")).strip()
            carp_exp = str(item.get("carpeta", "")).strip()
            overrides = {
                "codigo_publicacion": item.get("codigo_publicacion", ""),
                "seccion": item.get("seccion", ""),
                "volumen": volumen,
                "numero": numero,
                "anio": anio,
            }
        else:
            art_id = str(item).strip()
            carp_exp = ""
            overrides = {
                "volumen": volumen,
                "numero": numero,
                "anio": anio,
            }

        try:
            carpeta_art = _resolver_carpeta_articulo(raiz, art_id, carp_exp)
            info_art = compilar_articulo(
                carpeta=carpeta_art,
                art_id=art_id,
                pagina_inicio_override=cursor_pagina,
                meta_overrides=overrides,
                actualizar_yaml=actualizar_yaml,
                formato_override=formato_fasc,
            )
            resumen.append(info_art)
            cursor_pagina = info_art["pagina_fin"] + 1

            # Copiar los 3 entregables finales a la carpeta consolidada del número
            nom = info_art["nombre_salida"]
            for ext in (".pdf", ".html", ".xml"):
                src = carpeta_art / "salida" / f"{nom}{ext}"
                if src.exists():
                    shutil.copy2(src, carpeta_salida_global / f"{nom}{ext}")
        except Exception as exc:
            print(f"\n[ERROR] Falló el artículo {art_id}: {exc}\n")
            errores.append((art_id, str(exc)))
        print()

    lineas_tabla = [
        f"Índice de paginación consecutiva — Revista del Museo de Antropología Vol. {volumen} ({numero}), {anio}",
        "=" * 92,
        f"{'Código':<14} {'ID OJS':<8} {'Páginas':<10} {'Folios':<8} {'Formato':<13} {'Sección':<18} Título",
        "-" * 92,
    ]
    for r in resumen:
        lineas_tabla.append(
            f"{r['codigo_publicacion']:<14} {r['id_ojs']:<8} {r['paginas']:<10} "
            f"{r['total_paginas']:<8} {r['formato']:<13} {r['seccion']:<18} {r['titulo']}"
        )
    texto_resumen = "\n".join(lineas_tabla) + "\n"
    ruta_resumen = carpeta_salida_global / f"paginacion_v{volumen}n{numero}.txt"
    ruta_resumen.write_text(texto_resumen, encoding="utf-8")

    ruta_00b = generar_00b(
            raiz=raiz,
            carpeta_salida=carpeta_salida_global,
            volumen=volumen,
            numero=numero,
            anio=anio,
            resumen_articulos=resumen,
            )
            
    print(f"Índice preliminar/final (00b) generado en: {ruta_00b}")
    
    print(texto_resumen)
    print(f"Entregables consolidados y resumen en: {carpeta_salida_global}")
    auditar_salida_fasciculo(raiz, cfg=cfg, estricto=not forzar)
    if errores:
        print("\nATENCIÓN — Artículos con error (revisar y volver a correr):")
        for eid, msg in errores:
            print(f"  - ID {eid}: {msg}")


if __name__ == "__main__":
    args = sys.argv[1:]
    fmt = None
    solo_auditar = False
    solo_auditar_salida = False
    forzar = False
    pos = []
    idx = 0
    while idx < len(args):
        if args[idx] in ("--formato", "-f") and (idx + 1) < len(args):
            fmt = args[idx + 1].strip().lower()
            idx += 2
        elif args[idx] == "--solo-auditar":
            solo_auditar = True
            idx += 1
        elif args[idx] == "--solo-auditar-salida":
            solo_auditar_salida = True
            idx += 1
        elif args[idx] == "--forzar":
            forzar = True
            idx += 1
        else:
            pos.append(args[idx])
            idx += 1
    destino = pos[0] if pos else "."
    try:
        procesar_fasciculo(destino, formato_cli=fmt, solo_auditar=solo_auditar, solo_auditar_salida=solo_auditar_salida, forzar=forzar)
    except ValueError as err:
        print(f"\n[DETENIDO] {err}")
        sys.exit(1)
