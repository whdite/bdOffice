"""Exercise the production NSIS identity/association macros without installing either app.

Windows only; point NSIS_MAKENSIS at electron-builder's cached Unicode makensis.
Every registry read/write is redirected to a unique disposable HKCU subtree.
No real product keys, installed executable, profiles, default apps or PATH are touched.
"""
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import uuid

if sys.platform != "win32":
    print("SKIP: requires Windows")
    raise SystemExit(0)
import winreg

REPO = Path(__file__).resolve().parents[1]
BUILD = REPO / "apps" / "shell" / "build"
KEY = r"Software\BigDogOfficeInstallerTests" + "\\" + uuid.uuid4().hex
LEGACY = KEY + r"\legacy-install"
LEGACY_UNINSTALL = KEY + r"\legacy-uninstall"
INSTALL = KEY + r"\install"
UNINSTALL = KEY + r"\uninstall"
CLASSES = KEY + r"\classes"
CAPABILITIES = KEY + r"\capabilities"
REGISTERED_APPS = KEY + r"\registered-apps"
RESULTS = KEY + r"\results"
PRODUCT = "大狗Office"
PENDING = "BigDogLegacyInstallLocationPending"
ACCESS = winreg.KEY_READ | winreg.KEY_WRITE | winreg.KEY_WOW64_64KEY


def put(key, name, value):
    assert key.startswith(KEY + "\\")
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key, 0, ACCESS) as h:
        winreg.SetValueEx(h, name, 0, winreg.REG_SZ, value)


def get(key, name=""):
    assert key.startswith(KEY + "\\")
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, ACCESS) as h:
            return winreg.QueryValueEx(h, name)[0]
    except FileNotFoundError:
        return None


def has_value(key, name):
    assert key.startswith(KEY + "\\")
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, ACCESS) as h:
            winreg.QueryValueEx(h, name)
            return True
    except FileNotFoundError:
        return False


def wipe_fixture(key=KEY):
    # Hard scope guard: never recurse through a real product/Classes tree.
    assert key == KEY or key.startswith(KEY + "\\")
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, ACCESS) as h:
            while True:
                try:
                    child = winreg.EnumKey(h, 0)
                except OSError:
                    break
                wipe_fixture(key + "\\" + child)
        winreg.DeleteKeyEx(winreg.HKEY_CURRENT_USER, key, winreg.KEY_WOW64_64KEY, 0)
    except FileNotFoundError:
        pass


def compiler():
    if os.environ.get("NSIS_MAKENSIS"):
        return Path(os.environ["NSIS_MAKENSIS"])
    system = shutil.which("makensis")
    if system:
        return Path(system)
    cache = Path(os.environ["LOCALAPPDATA"]) / "electron-builder" / "Cache"
    candidates = sorted(cache.glob("nsis-*/nsis-*/makensis.exe"))
    if not candidates:
        raise RuntimeError("Run a Windows electron-builder build or set NSIS_MAKENSIS.")
    return candidates[-1]


def main():
    with tempfile.TemporaryDirectory(prefix="bigdog-identity-test-") as directory:
        fixture = Path(directory).resolve()
        owned = fixture / "old-bigdog"
        other = fixture / "official"
        fresh = fixture / "new-bigdog"
        for location, exe in [(owned, "bigdogoffice.exe"), (other, "genoffice.exe")]:
            (location / "resources").mkdir(parents=True)
            (location / exe).write_text("identity-test marker only")
            (location / ("Uninstall " + exe)).write_text("never executed")
            (location / "resources" / "app.asar").write_text("identity-test marker only")
        fresh.mkdir()
        exe = fixture / "harness.exe"
        script = fixture / "harness.nsi"
        script.write_text(
            f'''
Unicode true
Name "BigDogOffice installer macro regression"
OutFile "{exe}"
RequestExecutionLevel user
SilentInstall silent
InstallDir "{owned}"
!include "LogicLib.nsh"
!include "FileFunc.nsh"
!define PRODUCT_NAME "{PRODUCT}"
!define BIGDOG_LEGACY_INSTALL_KEY "{LEGACY}"
!define BIGDOG_LEGACY_UNINSTALL_KEY "{LEGACY_UNINSTALL}"
!define INSTALL_REGISTRY_KEY "{INSTALL}"
!define UNINSTALL_REGISTRY_KEY "{UNINSTALL}"
!define BIGDOG_CLASSES_ROOT "{CLASSES}"
!define BIGDOG_CAPABILITIES_KEY "{CAPABILITIES}"
!define BIGDOG_REGISTERED_APPS_KEY "{REGISTERED_APPS}"
!define BIGDOG_TEST_CLASSES
!include "{BUILD / 'install-identity.nsh'}"
!include "{BUILD / 'windows-associations.nsh'}"
Var TestAction
Var TestForeign
Var installMode
Section
  SetRegView 64
  SetShellVarContext current
  ${{GetParameters}} $R0
  ${{GetOptions}} $R0 "/test=" $TestAction
  ${{If}} $TestAction == "seed"
    !insertmacro BigDogReadOwnedLegacy HKCU /currentuser $BigDogLegacyUserPath
    WriteRegStr HKCU "{RESULTS}" "owned" "$BigDogLegacyUserPath"
    !insertmacro BigDogSeedOwnedLegacy HKCU $BigDogLegacyUserPath
  ${{ElseIf}} $TestAction == "scope"
    !insertmacro BigDogReadOwnedLegacy HKCU /allusers $BigDogLegacyMachinePath
    WriteRegStr HKCU "{RESULTS}" "owned" "$BigDogLegacyMachinePath"
  ${{ElseIf}} $TestAction == "cleanup"
    !insertmacro BigDogCleanupMigrationSeed HKCU
  ${{ElseIf}} $TestAction == "commit"
    !insertmacro BigDogCommitLegacyMigration HKCU /currentuser
  ${{ElseIf}} $TestAction == "protect"
    !insertmacro BigDogForeignDestination HKCU /currentuser $TestForeign
    WriteRegStr HKCU "{RESULTS}" "foreign" "$TestForeign"
  ${{ElseIf}} $TestAction == "register"
    !insertmacro BigDogRegisterCapabilities
    !insertmacro BigDogAssociationRows BigDogRegisterAssociation
    !insertmacro BigDogRegisterShellNew "docx" "BigDogOffice.docx"
    !insertmacro BigDogRegisterShellNew "xlsx" "BigDogOffice.xlsx"
  ${{ElseIf}} $TestAction == "unregister"
    !insertmacro BigDogUnregisterShellNew "docx" "BigDogOffice.docx"
    !insertmacro BigDogUnregisterShellNew "xlsx" "BigDogOffice.xlsx"
    !insertmacro BigDogRemoveExplorerMenus
    !insertmacro BigDogAssociationRows BigDogUnregisterAssociation
    !insertmacro BigDogAssociationRows BigDogUnregisterLegacyDefault
    !insertmacro BigDogAssociationRows BigDogUnregisterLegacyClass
    !insertmacro BigDogUnregisterCapabilities
  ${{Else}}
    SetErrorLevel 2
    Quit
  ${{EndIf}}
  SetErrorLevel 0
SectionEnd
''',
            encoding="utf-8-sig",
        )
        build = subprocess.run([str(compiler()), "/V2", str(script)], capture_output=True)
        if build.returncode:
            raise RuntimeError((build.stdout + build.stderr).decode("utf-8", "replace"))

        def run(action, dest=owned):
            # /D is the NSIS built-in destination argument; it must be last.
            # The fixture executable neither extracts nor runs installers.
            cmd = f'"{exe}" /S /test={action} /D={dest}'
            subprocess.run(cmd, check=True, timeout=20, creationflags=subprocess.CREATE_NO_WINDOW)

        def record_old(location, product, scope="/currentuser", binary="bigdogoffice.exe"):
            put(LEGACY, "InstallLocation", str(location))
            put(LEGACY, "ShortcutName", product)
            put(LEGACY_UNINSTALL, "DisplayName", f"{product} 1.2.1")
            put(LEGACY_UNINSTALL, "DisplayVersion", "1.2.1")
            put(LEGACY_UNINSTALL, "UninstallString", f'"{location / ("Uninstall " + binary)}" {scope}')

        def record_new(location):
            put(INSTALL, "InstallLocation", str(location))
            put(UNINSTALL, "UninstallString", f'"{location / "Uninstall bigdogoffice.exe"}" /currentuser')

        # The products coexist on disk before any migration.
        record_old(owned, PRODUCT)
        run("seed")
        assert get(RESULTS, "owned") == str(owned)
        assert get(INSTALL, "InstallLocation") == str(owned)
        assert get(INSTALL, PENDING) == str(owned)
        assert get(UNINSTALL, "UninstallString") is None
        run("protect")
        assert get(RESULTS, "foreign") == "0"
        run("cleanup")
        assert get(INSTALL, "InstallLocation") is None
        assert get(LEGACY, "InstallLocation") == str(owned)
        run("seed")
        record_new(owned)
        run("commit")
        assert get(LEGACY, "InstallLocation") is None and get(LEGACY_UNINSTALL, "UninstallString") is None
        assert get(INSTALL, PENDING) is None and get(INSTALL, "InstallLocation") == str(owned)
        assert (other / "genoffice.exe").exists()
        print("PASS: owned old installation is adopted in place only after the new receipt; cancel is reversible.")

        wipe_fixture()
        record_old(other, "GenOffice", binary="genoffice.exe")
        run("seed")
        assert get(RESULTS, "owned") == ""
        assert get(INSTALL, "InstallLocation") is None
        run("protect", other)
        assert get(RESULTS, "foreign") == "1"
        run("protect", fresh)
        assert get(RESULTS, "foreign") == "0"
        record_new(fresh)
        run("commit", fresh)
        assert get(LEGACY, "InstallLocation") == str(other)
        assert get(LEGACY_UNINSTALL, "UninstallString").startswith(f'"{other}')
        assert get(INSTALL, "InstallLocation") == str(fresh)
        print("PASS: foreign shared GUID is retained; a separate new install is registered safely.")

        wipe_fixture()
        record_old(owned, PRODUCT)
        (owned / "genoffice.exe").write_text("mixed installation marker")
        try:
            run("seed")
            assert get(RESULTS, "owned") == ""
            run("protect")
            assert get(RESULTS, "foreign") == "1"
        finally:
            (owned / "genoffice.exe").unlink()
        put(LEGACY_UNINSTALL, "UninstallString", "unexpected-uninstaller.exe")
        run("seed")
        assert get(RESULTS, "owned") == ""
        run("protect")
        assert get(RESULTS, "foreign") == "1"
        assert get(INSTALL, "InstallLocation") is None
        print("PASS: mixed directories and ambiguous old registrations cannot be adopted or overwritten.")

        wipe_fixture()
        record_old(owned, PRODUCT)
        run("seed")
        record_old(other, "GenOffice", binary="genoffice.exe")
        run("seed")
        assert get(INSTALL, "InstallLocation") is None and get(INSTALL, PENDING) is None
        record_new(fresh)
        record_old(owned, PRODUCT)
        run("seed")
        assert get(INSTALL, "InstallLocation") == str(fresh)
        run("commit", fresh)
        assert get(LEGACY, "InstallLocation") == str(owned)
        record_old(owned, PRODUCT, scope="/allusers")
        run("seed")
        assert get(RESULTS, "owned") == ""
        run("scope")
        assert get(RESULTS, "owned") == str(owned)
        print("PASS: stale seeds, existing new installs, custom directories and scope checks are safe.")

        wipe_fixture()
        foreign_command = f'"{other / "genoffice.exe"}" "%1"'
        own_command = f'"{owned / "bigdogoffice.exe"}" "%1"'
        put(CLASSES + r"\.docx", "", "Word Document")
        put(CLASSES + r"\Word Document\shell\open\command", "", foreign_command)
        put(CLASSES + r"\.xlsx", "", "Excel Workbook")
        put(CLASSES + r"\Excel Workbook\shell\open\command", "", f'{owned / "bigdogoffice.exe"} "%1"')
        put(CLASSES + r"\.txt", "", "txtfile")
        put(REGISTERED_APPS, "GenOffice", "another-capabilities-key")
        quick = CLASSES + r"\BigDogOffice.QuickActions"
        menu = CLASSES + r"\SystemFileAssociations\.docx\shell\BigDogOffice.QuickActions"
        other_menu = CLASSES + r"\Directory\Background\shell\BigDogOffice.QuickActions.02-xlsx"
        new_docx = CLASSES + r"\Directory\Background\shell\BigDogOffice.QuickActions.01-docx"
        template = CLASSES + r"\.docx\BigDogOffice.docx\ShellNew"
        owner = str(owned / "bigdogoffice.exe")
        put(quick, "BigDogOwner", owner)
        put(quick, "New-xlsx", "off")
        put(menu, "BigDogOwner", owner)
        put(other_menu, "BigDogOwner", "different")
        put(new_docx, "BigDogOwner", owner)
        put(CLASSES + r"\.wps", "", "WPS.Document")
        run("register")
        assert get(template, "FileName") == str(owned / "resources/shell-new/blank.docx")
        assert get(CLASSES + r"\.xlsx\BigDogOffice.xlsx\ShellNew", "FileName") is None
        assert get(CLASSES + r"\.wps") == "WPS.Document"
        for ext in ["wps", "et", "dps"]:
            assert has_value(CLASSES + rf"\.{ext}\OpenWithProgids", "BigDogOffice." + ext)
        assert get(CLASSES + r"\.docx") == "Word Document"
        assert get(CLASSES + r"\Word Document\shell\open\command") == foreign_command
        assert get(CLASSES + r"\BigDogOffice.docx\shell\open\command") == own_command
        assert get(CLASSES + r"\BigDogOffice.docx\DefaultIcon") == str(owned / "resources/file-icons/docx.ico") + ",0"
        assert get(CLASSES + r"\.xlsx") == "BigDogOffice.xlsx"
        assert get(CLASSES + r"\.txt") == "txtfile"
        assert get(CLASSES + r"\.doc") is None
        assert has_value(CLASSES + r"\.docx\OpenWithProgids", "BigDogOffice.docx")
        assert get(CAPABILITIES + r"\FileAssociations", ".docx") == "BigDogOffice.docx"
        assert get(REGISTERED_APPS, "BigDogOffice") == CAPABILITIES
        run("unregister", fresh)  # a different install cannot remove these registrations
        assert get(CLASSES + r"\BigDogOffice.docx\shell\open\command") == own_command
        assert get(menu, "BigDogOwner") == owner and get(quick, "BigDogOwner") == owner
        run("unregister")
        assert get(menu, "BigDogOwner") is None and get(quick, "BigDogOwner") is None
        assert get(template, "FileName") is None
        assert get(other_menu, "BigDogOwner") == "different"
        assert get(new_docx, "BigDogOwner") is None
        assert get(CLASSES + r"\.wps") == "WPS.Document"
        print("PASS: Explorer opt-outs, WPS defaults and owned menu cleanup.")
        assert get(CLASSES + r"\.docx") == "Word Document"
        assert get(CLASSES + r"\Word Document\shell\open\command") == foreign_command
        assert get(CLASSES + r"\BigDogOffice.docx\shell\open\command") is None
        assert not has_value(CLASSES + r"\.docx\OpenWithProgids", "BigDogOffice.docx")
        assert get(CLASSES + r"\Excel Workbook\shell\open\command") is None
        assert get(CLASSES + r"\.txt") == "txtfile"
        assert get(REGISTERED_APPS, "GenOffice") == "another-capabilities-key"
        assert get(REGISTERED_APPS, "BigDogOffice") is None
        print("PASS: defaults, OpenWith, capabilities, icon and uninstall ownership do not disturb GenOffice.")


if __name__ == "__main__":
    try:
        main()
    finally:
        wipe_fixture()
