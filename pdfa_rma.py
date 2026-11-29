import shutil
from pathlib import Path
import subprocess


def resolver_carpeta_salida(carpeta_articulo: Path) -> Path:
    carpeta = Path(carpeta_articulo)
    salida = carpeta / "salida"
    salida.mkdir(parents=True, exist_ok=True)
    return salida


def buscar_pdf_articulo(carpeta_articulo: Path, art_id: str | None = None) -> Path:
    salida = resolver_carpeta_salida(carpeta_articulo)
    pdfs = [
        p for p in salida.glob("*.pdf")
        if p.is_file() and not p.name.endswith("_pdfa.pdf")
    ]
    if not pdfs:
        raise FileNotFoundError(f"No hay PDF base en {salida}")

    if art_id:
        con_id = [p for p in pdfs if str(art_id) in p.stem]
        if con_id:
            pdfs = con_id

    return max(pdfs, key=lambda p: p.stat().st_mtime)


def convertir_a_pdfa_2b(pdf_entrada: Path, pdf_salida: Path | None = None) -> Path:
    origen = Path(pdf_entrada)
    if not origen.is_file():
        raise FileNotFoundError(f"No existe el PDF de entrada: {origen}")

    destino = Path(pdf_salida) if pdf_salida else origen.with_name(f"{origen.stem}_pdfa.pdf")
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_name(f".{destino.name}.tmp")
    log_path = destino.with_name(f".{destino.name}.gs.log")

    gs_exe = (
        shutil.which("gswin64c")
        or shutil.which("gswin64c.exe")
        or shutil.which("gs")
        or r"C:\Program Files\gs\gs10.08.0\bin\gswin64c.exe"
    )

    cmd = [
        gs_exe,
        "-dQUIET",
        "-dPDFA=2",
        "-dNOOUTERSAVE",
        "-sProcessColorModel=DeviceRGB",
        "-sDEVICE=pdfwrite",
        "-dPDFACompatibilityPolicy=1",
        "-o",
        str(tmp),
        str(origen),
    ]

    try:
        with open(log_path, "w", encoding="utf-8", errors="replace") as log_file:
            proc = subprocess.run(
                cmd,
                stdout=log_file,
                stderr=subprocess.STDOUT,
                timeout=120,
            )
    except subprocess.TimeoutExpired as exc:
        tmp.unlink(missing_ok=True)
        log_path.unlink(missing_ok=True)
        raise TimeoutError(f"Ghostscript excedió el tiempo límite al convertir {origen.name}") from exc

    err = ""
    if log_path.is_file():
        err = log_path.read_text(encoding="utf-8", errors="replace").strip()
        log_path.unlink(missing_ok=True)

    if proc.returncode != 0 or not tmp.is_file() or tmp.stat().st_size == 0:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"Error en Ghostscript (código {proc.returncode}): {err}")

    tmp.replace(destino)
    return destino

def generar_pdfa_articulo(carpeta_articulo: Path, art_id: str | None = None) -> Path:
    pdf_base = buscar_pdf_articulo(carpeta_articulo, art_id=art_id)
    return convertir_a_pdfa_2b(pdf_base)


def ejecutar_pipeline_articulo(
    carpeta_articulo: Path,
    art_id: str,
    generar_pdfa: bool = True,
    **kwargs,
) -> dict:
    from maquetar_rma import compilar_articulo

    res = compilar_articulo(carpeta_articulo, art_id, **kwargs)
    pdf_a = generar_pdfa_articulo(carpeta_articulo, art_id=art_id) if generar_pdfa else None
    return {"compilacion": res, "pdf_a": pdf_a}

