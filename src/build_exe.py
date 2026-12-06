r"""Builds the RDA Pólizas D&A executable and the .zip handed to the stakeholders. Run it on Windows WITH THE VIRTUAL
ENVIRONMENT ACTIVE (.venv\Scripts\activate, then python build_exe.py): PyInstaller packs what the running interpreter
can import, so a clean venv keeps the folder small.
"""

import importlib
import os
import shutil
import subprocess
import sys

# --onedir -> dist/<NOMBRE_APP>/<NOMBRE_APP>.exe (folder: .exe + _internal/): starts faster than --onefile, trips
# corporate antivirus less, and config.json stays next to the .exe.
NOMBRE_APP = "RDA_Polizas_DA"

# Optional icon (.ico), used only if the file exists.
ICONO = os.path.join("assets", "logo_rda.ico")

ARCHIVOS_REQUERIDOS = [
    "main.py",
    "interfaz_GUI.py",
    "controller.py",
    "Consolidacion.py",
    "Comparativos.py",
    "Reservas_Manuales.py",
    "Create_Poliza_SAP.py",
    "Create_Poliza_Batch.py",
    "Upload_SAP.py",
    "send_emails.py",
    "utils.py",
]

# (import name, pip name) of what the executable cannot work without. Pillow is here because openpyxl SILENTLY drops
# the images of every workbook it re-saves when Pillow is missing.
DEPENDENCIAS = (
    ("pandas", "pandas"),
    ("openpyxl", "openpyxl"),
    ("win32com.client", "pywin32"),
    ("PIL.Image", "Pillow"),
)

# Modules PyInstaller does not detect on its own (imported inside functions, or loaded by pywin32 at run time:
# win32timezone is needed as soon as Excel hands back a date).
IMPORTS_OCULTOS = [
    "openpyxl", "openpyxl.cell._writer", "openpyxl.formula.translate", "pandas", "PIL.Image",
    "win32com", "win32com.client", "pythoncom", "pywintypes", "win32timezone",
    "Comparativos", "Reservas_Manuales",
]

# Heavy libraries the app never imports (they sneak in from a non-clean environment). PIL is NOT here on purpose.
# If the .exe fails with ModuleNotFoundError for one of these, remove it from the list.
MODULOS_EXCLUIDOS = [
    "matplotlib", "scipy", "IPython", "jedi", "parso", "tornado", "zmq",
    "nbformat", "jsonschema", "prompt_toolkit", "psutil",
    "contourpy", "kiwisolver",
]


def ruta_ejecutable():
    """Where PyInstaller leaves the .exe (to check the build really produced it)."""
    return os.path.join("dist", NOMBRE_APP, f"{NOMBRE_APP}.exe")


def _tamano_mb(ruta):
    """Size in MB of a file, or of a whole folder."""
    if os.path.isfile(ruta):
        total = os.path.getsize(ruta)
    else:
        total = sum(
            os.path.getsize(os.path.join(raiz, nombre))
            for raiz, _subcarpetas, archivos in os.walk(ruta)
            for nombre in archivos
        )
    return total / (1024 * 1024)


def check_source_files():
    """Check that every required source file exists."""
    print("🔍 Verificando archivos fuente...")
    todos_ok = True
    for archivo in ARCHIVOS_REQUERIDOS:
        if os.path.isfile(archivo):
            print(f"   ✅ {archivo}")
        else:
            print(f"   ❌ {archivo} — NO ENCONTRADO")
            todos_ok = False
    return todos_ok


def check_entorno():
    """Warn when no virtual environment is active (never blocks)."""
    if sys.prefix == sys.base_prefix:
        print("⚠️  No hay un entorno virtual activo: el ejecutable puede salir mucho más pesado.")
        print(r"    Recomendado:  python -m venv .venv   y luego   .venv\Scripts\activate")
    else:
        print(f"✅ Entorno virtual activo: {sys.prefix}")


def check_dependencias():
    """False when a library the app needs cannot be imported: a build without it would only fail on the user's PC."""
    print("🔍 Verificando librerías...")
    faltan = []
    for modulo, paquete in DEPENDENCIAS:
        try:
            importlib.import_module(modulo)
            print(f"   ✅ {paquete}")
        except ImportError as e:
            print(f"   ❌ {paquete} — no se pudo importar: {e}")
            faltan.append(paquete)
    if faltan:
        print(f'\n💡 Instálalas con:  "{sys.executable}" -m pip install {" ".join(faltan)}')
    return not faltan


def install_pyinstaller():
    """Install PyInstaller if it is not available. False if that fails."""
    try:
        import PyInstaller  # noqa: F401
        print("✅ PyInstaller ya está instalado")
        return True
    except ImportError:
        print("📦 Instalando PyInstaller...")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
    except subprocess.CalledProcessError as e:
        print(f"❌ No se pudo instalar PyInstaller: {e}")
        return False
    print("✅ PyInstaller instalado correctamente")
    return True


def comando_pyinstaller():
    """The PyInstaller command line."""
    # As a MODULE of THIS interpreter (sys.executable), never the 'pyinstaller' on PATH: that one
    # could be the global Python's and would bundle its whole site-packages.
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onedir",
        "--windowed",  # no console window (GUI app)
        f"--name={NOMBRE_APP}",
        f"--icon={ICONO if os.path.isfile(ICONO) else 'NONE'}",
        "--clean",
        "--noconfirm",
    ]
    cmd += [f"--hidden-import={modulo}" for modulo in IMPORTS_OCULTOS]
    cmd += [f"--exclude-module={modulo}" for modulo in MODULOS_EXCLUIDOS]
    cmd.append("main.py")
    return cmd


def create_executable():
    """Build the executable and zip it. True only if the .exe is where it should be AND the .zip was written."""
    carpeta = os.path.dirname(ruta_ejecutable())
    ruta_zip = f"{carpeta}.zip"
    # A .zip from an earlier build must never be mistaken for this one.
    try:
        if os.path.exists(ruta_zip):
            os.remove(ruta_zip)
    except OSError as e:
        print(f"❌ No pude borrar el .zip anterior ({ruta_zip}): {e}")
        return False

    print("🚀 Creando ejecutable...")
    try:
        subprocess.run(comando_pyinstaller(), check=True)
    except subprocess.CalledProcessError as e:
        print(f"❌ Error creando ejecutable: {e}")
        print("\n💡 Sugerencias:")
        print(f"   - Cierra {NOMBRE_APP}.exe si está abierto (y la carpeta 'dist' en el Explorador)")
        print("   - Si es un ModuleNotFoundError de una librería que SÍ se usa,")
        print("     quítala de MODULOS_EXCLUIDOS (hasta arriba de este script)")
        return False

    exe_path = ruta_ejecutable()
    if not os.path.isfile(exe_path):
        print("❌ Error: No se encontró el ejecutable después de la compilación")
        print(f"   Lo esperaba en: {exe_path}")
        return False

    # Zipped right now, before anyone opens the app: opening it creates a config.json with THIS user's paths.
    print("🗜️  Comprimiendo la carpeta...")
    try:
        shutil.make_archive(carpeta, "zip", root_dir="dist", base_dir=NOMBRE_APP)
    except OSError as e:
        print(f"❌ El ejecutable quedó creado, pero no pude comprimirlo: {e}")
        return False

    print("✅ ¡Ejecutable creado exitosamente!")
    print(f"📁 Ubicación: {exe_path}")
    print(f"📊 Tamaño: {_tamano_mb(carpeta):,.1f} MB la carpeta completa | {_tamano_mb(ruta_zip):,.1f} MB el .zip")
    imprimir_instrucciones(ruta_zip)
    return True


def imprimir_instrucciones(ruta_zip):
    """What to send and what each user's computer needs."""
    print("\n📋 INSTRUCCIONES PARA COMPARTIR:")
    print(f"1. Comparte el archivo {ruta_zip}")
    print("2. El usuario lo descomprime en una carpeta suya (p. ej. Documentos) y abre")
    print(f"   {NOMBRE_APP}.exe desde ahí (el .exe NO funciona si se saca solo de la carpeta)")
    print("3. No requiere tener Python instalado")
    print("4. Sí requiere: Excel de escritorio; para los correos, Outlook CLÁSICO (el 'nuevo")
    print("   Outlook' no permite automatizarlo); para subir, SAP GUI con sesión activa y scripting")
    print("5. Cada usuario captura sus correos en 'Destinatarios de los correos' (paso 2)")
    print("6. Los resultados se guardan en 'Output'; los originales NO se modifican")
    print("7. Si el antivirus o Windows bloquean el .exe (no está firmado), consulta a TI")


def main():
    print("🔨 CONSTRUCCIÓN DE EJECUTABLE - RDA PÓLIZAS D&A")
    print("=" * 60)
    # Everything is relative to this script's folder, wherever it is launched from.
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    if not check_source_files():
        print("\n❌ Faltan archivos fuente: 'build_exe.py' debe estar en la carpeta de los .py del proyecto.")
        return False

    print()
    check_entorno()
    print()
    if not check_dependencias():
        return False
    print()
    if not install_pyinstaller():
        return False
    print()

    ok = create_executable()
    print("\n🎉 ¡Proceso completado!" if ok
          else "\n⚠️ El proceso terminó con errores (revisa los mensajes de arriba).")
    return ok


if __name__ == "__main__":
    # Windows consoles with a legacy code page cannot print the emojis: never let that abort the build.
    for flujo in (sys.stdout, sys.stderr):
        if hasattr(flujo, "reconfigure"):
            flujo.reconfigure(errors="replace")
    sys.exit(0 if main() else 1)
