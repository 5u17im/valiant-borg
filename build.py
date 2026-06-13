"""
SenseConvert — Build Script
Genera el ejecutable portable (.exe) usando PyInstaller.
Uso: python build.py
"""

import os
import sys
import subprocess
import shutil
import time
from pathlib import Path

APP_NAME = "SenseConvert"
ICON_FILE = "icon.ico"
MAIN_SCRIPT = "app.py"
DIST_DIR = "dist"


def find_customtkinter_path() -> str:
    """Localiza la carpeta de customtkinter para incluir sus assets."""
    import customtkinter
    return os.path.dirname(customtkinter.__file__)


def build():
    print(f"\n{'='*60}")
    print(f"  {APP_NAME} — Build EXE (PyInstaller)")
    print(f"{'='*60}\n")

    # Cerrar cualquier instancia activa de SenseConvert para evitar bloqueos de archivo
    print("  Verificando procesos activos de SenseConvert...")
    try:
        if sys.platform == "win32":
            res_kill = subprocess.run(["taskkill", "/f", "/im", f"{APP_NAME}.exe"], capture_output=True)
            if res_kill.returncode == 0:
                print("  [OK]  Instancias previas cerradas.")
            else:
                # Si no había instancias previas, taskkill retorna error de no encontrado, lo cual es normal.
                print("  [OK]  Sin instancias previas activas o ya cerradas.")
    except Exception as e:
        print(f"  [WARN] No se pudo verificar o cerrar instancias previas: {e}")

    ctk_path = find_customtkinter_path()
    print(f"  customtkinter path: {ctk_path}")

    # Separador de add-data para Windows
    sep = ";"

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--onefile",
        "--windowed",
        f"--name={APP_NAME}",
        f"--icon={ICON_FILE}",
        f"--add-data={ctk_path}{sep}customtkinter",
        "--version-file=version_info.txt",
        "--clean",
        # Ocultar consola de PowerShell
        "--hidden-import=PIL",
        "--hidden-import=PIL.Image",
        "--hidden-import=docx",
        "--hidden-import=pptx",
        "--hidden-import=fitz",
        "--hidden-import=pdf2docx",
        MAIN_SCRIPT,
    ]

    print(f"  Comando: {' '.join(cmd)}\n")
    print(f"  Compilando...\n")

    result = subprocess.run(cmd, cwd=os.path.dirname(os.path.abspath(__file__)))

    if result.returncode == 0:
        exe_path = os.path.join(DIST_DIR, f"{APP_NAME}.exe")
        if os.path.exists(exe_path):
            size_mb = os.path.getsize(exe_path) / (1024 * 1024)
            print(f"\n  [OK]  Build exitoso!")
            print(f"  [EXE] {exe_path}  ({size_mb:.1f} MB)")
            
            # Obtener la ruta absoluta formateada con barras diagonales para evitar problemas en PowerShell
            abs_exe_path = os.path.abspath(exe_path).replace("\\", "/")
            
            # Firmar el ejecutable usando un certificado auto-firmado de PowerShell
            print("  Firmando ejecutable con certificado de 'Nothing Sense'...")
            # Esperar a que se liberen posibles bloqueos de escritura sobre el archivo recién compilado
            time.sleep(2)
            
            ps_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sign_temp.ps1")
            ps_script = (
                f"$cert = Get-ChildItem Cert:\\CurrentUser\\My | Where-Object {{ $_.Subject -eq 'CN=Nothing Sense' }} | Select-Object -First 1;\n"
                f"if (-not $cert) {{\n"
                f"    $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=Nothing Sense' -CertStoreLocation 'Cert:\\CurrentUser\\My' -NotAfter (Get-Date).AddYears(5) -ErrorAction SilentlyContinue\n"
                f"}}\n"
                f"if ($cert) {{\n"
                f"    $sig = Set-AuthenticodeSignature -FilePath '{abs_exe_path}' -Certificate $cert -TimeStampServer 'http://timestamp.digicert.com' -ErrorAction SilentlyContinue\n"
                f"    if ($sig.Status -ne 'Valid') {{\n"
                f"        Set-AuthenticodeSignature -FilePath '{abs_exe_path}' -Certificate $cert -ErrorAction SilentlyContinue\n"
                f"    }}\n"
                f"}}\n"
            )
            
            try:
                with open(ps_file, "w", encoding="utf-8") as f:
                    f.write(ps_script)
                
                for intento in range(1, 4):
                    res = subprocess.run(
                        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_file],
                        capture_output=True,
                        text=True
                    )
                    # Verificar el estado de la firma
                    check_script = f"(Get-AuthenticodeSignature -FilePath '{abs_exe_path}').Status"
                    check_res = subprocess.run(["powershell", "-NoProfile", "-Command", "-"], input=check_script, text=True, capture_output=True)
                    status = check_res.stdout.strip()
                    
                    if status == "Valid":
                        print("  [OK]  Firma digital aplicada y verificada exitosamente (Valid).")
                        break
                    else:
                        if intento < 3:
                            print(f"  [INFO] Intento {intento} fallido (Estado: {status}). Reintentando en 1s...")
                            time.sleep(1)
                        else:
                            print(f"  [WARN]  La firma no quedo valida (Estado: {status}).")
                            if res.stderr:
                                print(f"  Errores de PowerShell al firmar:\n{res.stderr.strip()}")
                            if check_res.stderr:
                                print(f"  Errores al verificar:\n{check_res.stderr.strip()}")
            except Exception as e:
                print(f"  [WARN]  No se pudo aplicar la firma digital: {e}")
            finally:
                if os.path.exists(ps_file):
                    try:
                        os.remove(ps_file)
                    except Exception:
                        pass
                
            print(f"\n  El archivo .exe es portable -- copialo a cualquier PC con Windows 10/11.\n")
        else:
            print(f"\n  [WARN]  Build termino pero no se encontro el .exe")
    else:
        print(f"\n  [FAIL]  Build fallo (exit code {result.returncode})")
        sys.exit(1)

    # Limpiar archivos temporales de build
    for cleanup in ["build", f"{APP_NAME}.spec"]:
        p = Path(cleanup)
        if p.is_dir():
            shutil.rmtree(p, ignore_errors=True)
        elif p.is_file():
            p.unlink(missing_ok=True)

    print("  [CLEAN]  Archivos temporales limpiados.\n")


if __name__ == "__main__":
    build()
