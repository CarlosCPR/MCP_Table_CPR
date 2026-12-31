"""Instala la extensión de pyRevit, crea la clave local y agrega MCP_Table_CPR a la
configuración de Claude Desktop sin tocar tus otros MCP.

Uso:  uv run registrar.py "C:/ruta/de/tus/exportaciones"
Muestra el cambio, pide confirmación y guarda una copia de respaldo.
"""
import argparse
import json
import os
import secrets
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

opciones = argparse.ArgumentParser(description="Instala y registra MCP_Table_CPR")
opciones.add_argument("carpeta", help="carpeta donde se guardan los Excel")
opciones.add_argument("config", nargs="?", help="ruta de claude_desktop_config.json")
opciones.add_argument("--revit", default="auto", choices=["auto", "2024", "2025", "2026", "2027"],
                      help="auto trabaja con la versión que esté abierta")
opciones = opciones.parse_args()
carpeta = Path(opciones.carpeta).resolve()
if not carpeta.is_dir():
    sys.exit(f"No existe la carpeta: {carpeta}")

# Según cómo se instaló, Claude Desktop lee una carpeta u otra: se registra en todas las que haya
if opciones.config:
    configs = [Path(opciones.config)]
else:
    carpetas = [Path(os.environ.get("APPDATA", "")) / "Claude"]
    paquetes = Path(os.environ.get("LOCALAPPDATA", "")) / "Packages"
    carpetas += sorted(paquetes.glob("Claude_*/LocalCache/Roaming/Claude"))
    configs = [c / "claude_desktop_config.json" for c in carpetas if c.is_dir()]
    if not configs:
        sys.exit("No encontré Claude Desktop. Instálalo, ábrelo una vez, inicia sesión, ciérralo y "
                 "repite la instalación.")

NOMBRE, ANTERIOR = "MCP_Table_CPR", "mcp-bim"
leidos = []
for config in configs:
    try:
        datos = json.loads(config.read_text(encoding="utf-8-sig") or "{}") if config.is_file() else {}
        servidores = datos.setdefault("mcpServers", {})
        servidores.get(NOMBRE)
    except (ValueError, AttributeError):
        sys.exit(f"Este archivo de Claude tiene un error de formato y no lo toqué: {config}")
    leidos.append((config, datos, servidores))
otros = sorted({n for _, _, s in leidos for n in s if n not in (NOMBRE, ANTERIOR)})


def buscar_pyrevit():
    """pyrevit.exe, que permite activar Routes sin abrir Revit. None si no está."""
    for raiz in ("APPDATA", "PROGRAMDATA", "LOCALAPPDATA", "PROGRAMFILES"):
        for nombre in ("pyRevit-Master", "pyRevit CLI"):
            exe = Path(os.environ.get(raiz, "")) / nombre / "bin" / "pyrevit.exe"
            if os.environ.get(raiz) and exe.is_file():
                return str(exe)
    return shutil.which("pyrevit")


def pyrevit(*args):
    try:
        r = subprocess.run([PYREVIT, *args], capture_output=True, text=True, timeout=60, errors="replace")
        return r.returncode == 0, (r.stdout + r.stderr).strip()
    except (OSError, subprocess.SubprocessError) as e:
        return False, str(e)


PYREVIT = buscar_pyrevit()
nuevo = {
    "command": sys.executable,
    "args": [str(Path(__file__).resolve().parent / "server.py")],
    "env": {"MCP_TABLE_CPR_CARPETA": str(carpeta), "MCP_TABLE_CPR_REVIT": opciones.revit},
}
print("Archivo de Claude:", *configs, sep="\n  ")
print(f"MCP que se conservan: {otros or 'ninguno'}\nSe agrega o actualiza:")
origen = Path(__file__).resolve().parent / "MCP_Table_CPR.extension"
destino = Path(os.environ.get("APPDATA", "")) / "pyRevit" / "Extensions" / origen.name
clave = Path.home() / ".mcp_table_cpr" / "clave.txt"
vieja = destino.with_name("MCP-BIM.extension")
print(json.dumps({NOMBRE: nuevo}, indent=2, ensure_ascii=False))
print(f"Se copia la extensión a: {destino}\nClave local en: {clave}")
if any(ANTERIOR in s for _, _, s in leidos):
    print(f"Se quita la entrada anterior '{ANTERIOR}' (queda en el respaldo).")
if vieja.is_dir():
    print(f"La extensión anterior se mueve a: {clave.parent / vieja.name}")
if PYREVIT:
    print("Se activa Routes Server en la configuración de pyRevit.")
else:
    print("AVISO: no encontré pyRevit. Puedes seguir, pero sin pyRevit el MCP no se conecta a Revit.")
# MCP_TABLE_CPR_SI=1 instala sin preguntar: lo usan las pruebas automáticas
if os.environ.get("MCP_TABLE_CPR_SI") != "1" and input("¿Guardar? (s/n): ").strip().lower() != "s":
    sys.exit("Sin cambios.")
shutil.copytree(origen, destino, dirs_exist_ok=True)
clave.parent.mkdir(exist_ok=True)
if vieja.is_dir():
    guardada = clave.parent / vieja.name
    if guardada.exists():
        guardada = guardada.with_name(f"{vieja.stem}_{datetime.now():%Y%m%d_%H%M%S}.anterior")
    shutil.move(vieja, guardada)
if not clave.is_file():
    clave.write_text(secrets.token_urlsafe(32), encoding="utf-8")
for config, datos, servidores in leidos:
    if config.is_file():
        respaldo = config.with_name(f"{config.stem}_{datetime.now():%Y%m%d_%H%M%S}.bak")
        shutil.copy2(config, respaldo)
        print("Respaldo:", respaldo)
    servidores.pop(ANTERIOR, None)
    servidores[NOMBRE] = nuevo
    config.write_text(json.dumps(datos, indent=2, ensure_ascii=False), encoding="utf-8")
if PYREVIT:
    bien, texto = pyrevit("configs", "routes", "enable")
    print("Routes Server activado." if bien else
          "AVISO: no pude activar Routes. En Revit: pyRevit > Settings > Routes > Routes Server.")
    bien, texto = pyrevit("attached")
    if bien:
        print("Versiones de Revit que tienen pyRevit:", texto, sep="\n")
print("Listo. Reinicia Revit y Claude Desktop por completo.")
