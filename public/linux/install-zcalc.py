#!/usr/bin/env python3
"""Integración por usuario para rofi/drun y dmenu/run. Sin sudo ni cambios de defaults."""
import argparse
import configparser
import os
from pathlib import Path
import shlex
import shutil
import subprocess
import sys

MARKER = "# ZCalc launcher integration v1"
URL = "https://sammysunny.github.io/ZCalc/"


def desktop_data(path):
    data = configparser.ConfigParser(interpolation=None, strict=False)
    try:
        data.read(path, encoding="utf-8")
        section = data["Desktop Entry"]
        if section.get("Type") != "Application":
            return None
        if not section.get("Name", "").lower().startswith("zcalc"):
            return None
        if section.get("Hidden", "").lower() == "true":
            return None
        if not section.get("Exec"):
            return None
        return section
    except (OSError, configparser.Error, KeyError):
        return None


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--desktop", type=Path, help="Acceso .desktop de ZCalc creado por Chrome (si hay varios perfiles)")
    parser.add_argument("--uninstall", action="store_true", help="Quitar solo los dos archivos creados por este instalador")
    args = parser.parse_args()
    home = Path.home()
    apps = Path(os.environ.get("XDG_DATA_HOME", home / ".local/share")) / "applications"
    wrapper = home / ".local/bin/zcalc"
    entry = apps / "zcalc-launcher.desktop"
    if args.uninstall:
        for path in (entry, wrapper):
            if path.exists():
                if MARKER not in path.read_text(encoding="utf-8"):
                    sys.exit(f"No se modifica un archivo ajeno: {path}")
                path.unlink()
                print(f"Eliminado: {path}")
        return

    # Diagnosticar primero, no adivinar el app-id o perfil de Chrome.
    if args.desktop:
        source = args.desktop.expanduser().resolve()
        if source == entry or not desktop_data(source):
            sys.exit("El .desktop indicado no es una aplicación ZCalc válida.")
    else:
        candidates = []
        for directory in (apps, home / "Desktop", home / "Escritorio"):
            if directory.is_dir():
                candidates.extend(p.resolve() for p in directory.glob("*.desktop")
                                  if p != entry and desktop_data(p))
        candidates = sorted(set(candidates))
        if len(candidates) > 1:
            sys.exit("Hay varios accesos de ZCalc. Elegí uno con --desktop:\n" +
                     "\n".join(str(p) for p in candidates))
        source = candidates[0] if candidates else None

    if source:
        gio = shutil.which("gio")
        if not gio:
            sys.exit("Se requiere gio (paquete glib2 en Manjaro) para lanzar el acceso de Chrome.")
        # gio interpreta correctamente Exec y los códigos del .desktop, sin eval ni shell=True.
        command = f"exec {shlex.quote(gio)} launch {shlex.quote(str(source))}\n"
        print(f"Se reutilizará la app instalada: {source}")
    else:
        chrome = next((shutil.which(name) for name in
                       ("google-chrome-stable", "google-chrome", "chromium", "chromium-browser")
                       if shutil.which(name)), None)
        if not chrome:
            sys.exit("No se encontró Chrome/Chromium ni un acceso ZCalc instalado. Instalá ZCalc desde Chrome primero.")
        command = f"exec {shlex.quote(chrome)} --app={shlex.quote(URL)}\n"
        print("No hay acceso instalado: se creará una ventana de Chrome para ZCalc.")
        print("Esto no reemplaza la instalación PWA ni registra asociaciones de archivos.")

    for path in (wrapper, entry):
        if path.exists() and MARKER not in path.read_text(encoding="utf-8"):
            sys.exit(f"No se sobrescribe un archivo ajeno: {path}")
    wrapper.parent.mkdir(parents=True, exist_ok=True)
    apps.mkdir(parents=True, exist_ok=True)
    wrapper.write_text("#!/bin/sh\n" + MARKER +
                       '\nif [ "$#" -gt 0 ]; then\n'
                       '  printf "%s\\n" "Para abrir archivos, usá Abrir dentro de ZCalc." >&2\n'
                       '  exit 2\nfi\n' + command, encoding="utf-8")
    wrapper.chmod(0o755)
    # Desktop Entry Exec tiene su propio escape, distinto al del shell.
    escaped = str(wrapper).replace("\\", "\\\\").replace('"', '\\"').replace("`", "\\`").replace("$", "\\$").replace("%", "%%")
    entry.write_text(MARKER + "\n[Desktop Entry]\nType=Application\nName=ZCalc\n"
                     "Comment=Hoja de cálculo ZCalc\n"
                     f'Exec="{escaped}"\n'
                     "Icon=applications-office\nTerminal=false\nCategories=Office;Spreadsheet;\n"
                     "Keywords=Excel;Calc;planilla;csv;\nStartupNotify=true\n",
                     encoding="utf-8")
    updater = shutil.which("update-desktop-database")
    if updater:
        subprocess.run([updater, str(apps)], check=False)
    print(f"Creado: {wrapper}\nCreado: {entry}")
    print("Rofi: rofi -show drun (aplicaciones) o rofi -show run (comandos).")
    print("Dmenu: dmenu_run busca el comando zcalc en PATH.")
    if str(wrapper.parent) not in os.environ.get("PATH", "").split(os.pathsep):
        print('ATENCIÓN: agregá ~/.local/bin al PATH antes de iniciar i3:\n'
              'export PATH="$HOME/.local/bin:$PATH"\n'
              "Luego cerrá y volvé a iniciar la sesión. El script no modifica tus perfiles.")
    print("Si dmenu conserva una lista vieja: quitá únicamente ~/.cache/dmenu_run y volvé a abrirlo.")
    print("Desinstalar esta integración: python3 install-zcalc.py --uninstall")


if __name__ == "__main__":
    main()
