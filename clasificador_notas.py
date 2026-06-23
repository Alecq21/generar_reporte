# -*- coding: utf-8 -*-
r"""
Clasificador de Notas (Lite, 1 archivo)
...
Escanea SOLO los archivos que estén directamente dentro de:
  C:\Users\alejandra.quiroga.SG\Documents\Ale Quiroga\Clasificador de Notas

Reglas:
- Si cumple PSP -> mover a PSP\
- Si cumple INGRESOS -> mover a Ingresos\
- Sino -> _Sin_Clasificar\

Uso:
  cd "C:\\Users\\alejandra.quiroga.SG\\Documents\\Ale Quiroga\\Clasificador de Notas"
  python clasificador_notas.py --dry-run   # simula sin mover
  python clasificador_notas.py             # ejecuta real
"""

from __future__ import annotations
import argparse, datetime, re, shutil, sys
from pathlib import Path

# ==== extracción de texto básica ====
try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None
try:
    import docx  # python-docx
except Exception:
    docx = None

# ==== rutas / carpetas ====
BASE_DIR_DEF = r"C:\Users\alejandra.quiroga.SG\Documents\Ale Quiroga\Clasificador de Notas"
DIR_INGRESOS = "Ingresos"
DIR_PSP      = "PSP"
DIR_OTHER    = "_Sin_Clasificar"

# ==== patrones (case-insensitive) ====
# PSP: “PSP”, “Descripción y Perfil del cargo”, “Jefe/a de Departamento”,
#      “Solicitud de validación de la Descripción y Perfil”
PSP_TEXT_PATTERNS = [
    r"\bPSP\b",
    r"Descripci[oó]n\s+y\s+Perfil\s+del\s+carg[oa]",
    r"Solicitud\s+de\s+validaci[oó]n\s+de\s+la\s+Descripci[oó]n\s+y\s+Perfil",
    r"Jefe/?a\s+de\s+Departamento",
]

PSP_NAME_PATTERNS = [
    r"\bPSP\b",
    r"(desc|descrip|perfil).*puesto|perfil.*cargo",
]

# INGRESOS: frases provistas (Dto. 156/2024, nuevos ingresos, Anexo II + IF/NO GDEBA, etc.)
INGRESOS_TEXT_PATTERNS = [
    r"Se\s+remite\s+el\s+presente\s+en\s+el\s+marco\s+de\s+lo\s+establecido\s+en\s+el\s+Art[íi]culo\s*8\s+del\s+DECRE-?156-?2024-?GPBA",
    r"Solicitud\s+cobertura\s+cargos\s+(Dto\.|Decreto)\s*156/2024",
    r"solicitud\s+de\s+nuevos?\s+ingresos",
    r"\bnuevo\s+ingreso\b",
    r"Procedimiento\s+para\s+la\s+solicitud\s+de\s+nuevo/?s\s+ingresos\s+de\s+Personal",
    r"Nuevos\s+ingresos\s+PTT",
    # Códigos GDEBA con IF/NO (genéricos para tus ejemplos)
    r"\bIF-\d{4}-\d{8}-GDEBA-[A-Z0-9-]+\b",
    r"\bNO-\d{4}-\d{8}-GDEBA-[A-Z0-9-]+\b",
    r"GDEBA-SSHMECONGP",
    r"Anexo\s*II",
]

INGRESOS_NAME_PATTERNS = [
    r"ingreso|ingresos|dto\s*156|decreto\s*156|anexo\s*ii|IF-\d{4}-\d{8}-GDEBA|NO-\d{4}-\d{8}-GDEBA",
]

# Regla especial: si en las ÚLTIMAS 25 LÍNEAS aparecen AMBAS frases,
# también lo consideramos Ingresos
ULTIMAS_25_INGRESOS_DUO = [
    r"subsecretar[ií]a\s+de\s+gesti[oó]n\s+y\s+empleo\s+p[úu]blico",
    r"subsecretar[ií]a\s+de\s+hacienda",
]

# ==== helpers de FS ====
def ensure_dir(p: Path) -> None:
    p.mkdir(parents=True, exist_ok=True)

def mtime_dt(p: Path) -> datetime.datetime:
    return datetime.datetime.fromtimestamp(p.stat().st_mtime)

def format_out_name(base_template: str, src: Path) -> str:
    dt = mtime_dt(src)
    return base_template.format(
        año=f"{dt.year}",
        mes=f"{dt.month:02d}",
        dia=f"{dt.day:02d}",
        ext=src.suffix.lower().lstrip("."),
        base=src.stem,
    )

def avoid_collision(dst: Path) -> Path:
    if not dst.exists():
        return dst
    base, ext = dst.stem, dst.suffix
    i = 1
    while True:
        c = dst.with_name(f"{base} ({i}){ext}")
        if not c.exists():
            return c
        i += 1

def move_to(dst_dir: Path, src: Path, dry: bool) -> None:
    ensure_dir(dst_dir)
    dst = avoid_collision(dst_dir / src.name)
    if dry:
        print(f"[DRY] MOVE {src} -> {dst}")
    else:
        shutil.move(str(src), str(dst))
        print(f"MOVE {src} -> {dst}")

# ==== lectura de texto mínima ====
def leer_texto(path: Path, max_chars: int = 200_000) -> str:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return _pdf_text(path, max_chars)
    if ext == ".docx":
        return _docx_text(path, max_chars)
    if ext in (".txt", ".csv", ".md", ".log"):
        return _txt_text(path)
    return ""  # otros: se intenta por nombre

def _pdf_text(path: Path, max_chars: int) -> str:
    if not fitz:
        return ""
    try:
        doc = fitz.open(path)
        out, total = [], 0
        for page in doc:
            t = page.get_text("text")
            out.append(t); total += len(t)
            if total >= max_chars:
                break
        doc.close()
        return "\n".join(out)
    except Exception:
        return ""

def _docx_text(path: Path, max_chars: int) -> str:
    if not docx:
        return ""
    try:
        d = docx.Document(str(path))
        tx = "\n".join(p.text for p in d.paragraphs)
        return tx[:max_chars]
    except Exception:
        return ""

def _txt_text(path: Path) -> str:
    b = path.read_bytes()
    for enc in ("utf-8", "latin-1"):
        try:
            return b.decode(enc, errors="ignore")
        except Exception:
            continue
    return b.decode("utf-8", errors="ignore")

# ==== matchers ====
def _any_match_in_text(text: str, patterns: list[str]) -> bool:
    for pat in patterns:
        if re.search(pat, text, flags=re.IGNORECASE):
            return True
    return False

def _any_match_in_name(name: str, patterns: list[str]) -> bool:
    for pat in patterns:
        if re.search(pat, name, flags=re.IGNORECASE):
            return True
    return False

def _both_in_last25(text: str, pats: list[str]) -> bool:
    lines = text.splitlines()
    tail = "\n".join(lines[-25:]) if lines else ""
    return all(re.search(p, tail, flags=re.IGNORECASE) for p in pats)

def es_psp(file: Path, text: str) -> bool:
    return (
        _any_match_in_name(file.name, PSP_NAME_PATTERNS)
        or _any_match_in_text(text, PSP_TEXT_PATTERNS)
    )

def es_ingreso(file: Path, text: str) -> bool:
    return (
        _any_match_in_name(file.name, INGRESOS_NAME_PATTERNS)
        or _any_match_in_text(text, INGRESOS_TEXT_PATTERNS)
        or _both_in_last25(text, ULTIMAS_25_INGRESOS_DUO)
    )

# ==== core ====
def clasificar_archivo(file: Path, base_dir: Path, dry: bool) -> None:
    if not file.is_file():
        return
    # No volver a procesar lo que ya está clasificado
    if file.parent != base_dir:
        return

    text = leer_texto(file)

    # Prioridad: PSP primero (como pediste), luego Ingresos
    if es_psp(file, text):
        move_to(base_dir / DIR_PSP, file, dry)
        return

    if es_ingreso(file, text):
        move_to(base_dir / DIR_INGRESOS, file, dry)
        return

    move_to(base_dir / DIR_OTHER, file, dry)

def run(base_dir: Path, dry: bool) -> None:
    ensure_dir(base_dir / DIR_INGRESOS)
    ensure_dir(base_dir / DIR_PSP)
    ensure_dir(base_dir / DIR_OTHER)

    # SOLO archivos del directorio raíz (no recursivo)
    for p in base_dir.iterdir():
        if p.is_file():
            clasificar_archivo(p, base_dir, dry)

# ==== CLI ====
def parse_args():
    ap = argparse.ArgumentParser(description="Clasificador de Notas (Ingresos / PSP)")
    ap.add_argument("--base", default=BASE_DIR_DEF, help="Carpeta base a clasificar")
    ap.add_argument("--dry-run", action="store_true", help="Simular sin mover")
    return ap.parse_args()

def main():
    a = parse_args()
    base_dir = Path(a.base)
    if not base_dir.exists():
        print(f"ERROR: No existe la carpeta base: {base_dir}")
        sys.exit(1)
    run(base_dir, dry=a.dry_run)

if __name__ == "__main__":
    main()
