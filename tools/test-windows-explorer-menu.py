"""Read the actual Windows context menu built from the app's registration plan.

Run after installing the workspace dependencies. No installation, real file
associations or UI clicks. The Shell reads explicit keys in a temporary HKCU
subtree and we never call InvokeCommand.
"""

import ctypes as ct
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import uuid

if sys.platform != "win32":
    print("SKIP: Windows Shell required.")
    raise SystemExit(0)

import winreg

ROOT = Path(__file__).resolve().parents[1]
SHELL = ct.windll.shell32
USER = ct.windll.user32
PTR, UINT, HRESULT = ct.c_void_p, ct.c_uint, ct.c_long
PROGRAM = r"""
const {applyExplorerRegistry}=require('./apps/shell/src/main/explorer/registry.ts')
const {defaultExplorerSettings}=require('./apps/shell/src/shared/explorer.ts')
const cfg={...defaultExplorerSettings(),enabled:true}
cfg.custom.push({
  id:'user-'+require('node:crypto').randomUUID(),title:'按项目提炼',
  kind:'word',prompt:'测试',deliver:true,enabled:true
})
if(process.argv[3]==='partial') {
  cfg.actions=['new-xlsx','pdf']
  cfg.custom=[]
}
applyExplorerRegistry(cfg,process.argv[1],false,true,process.argv[2])
  .catch(error=>{console.error(error);process.exitCode=1})
"""


class Context(ct.Structure):
    # DEFCONTEXTMENU (shlobj_core.h)
    _fields_ = [
        ("hwnd", PTR), ("pcmcb", PTR), ("pidlFolder", PTR), ("psf", PTR),
        ("cidl", UINT), ("apidl", PTR), ("punkAssociationInfo", PTR),
        ("cKeys", UINT), ("aKeys", PTR),
    ]


def function(fn, result, *args):
    fn.restype, fn.argtypes = result, list(args)
    return fn


def method(obj, slot, result, *args):
    table = ct.cast(obj, ct.POINTER(ct.POINTER(PTR))).contents
    return ct.WINFUNCTYPE(result, PTR, *args)(table[slot])


def iid(name):
    return ct.create_string_buffer(uuid.UUID(name + "-0000-0000-c000-000000000046").bytes_le)


def check(hr):
    if hr < 0:
        raise RuntimeError(f"Shell error 0x{hr & 0xffffffff:08x}")


make_id = function(SHELL.ILCreateFromPathW, PTR, ct.c_wchar_p)
get_parent = function(SHELL.SHBindToParent, HRESULT, PTR, PTR, PTR, PTR)
create_context = function(SHELL.SHCreateDefaultContextMenu, HRESULT, PTR, PTR, PTR)
menu_count = function(USER.GetMenuItemCount, ct.c_int, PTR)
submenu = function(USER.GetSubMenu, PTR, PTR, ct.c_int)
menu_string = function(USER.GetMenuStringW, ct.c_int, PTR, UINT, ct.c_wchar_p, ct.c_int, UINT)


def captions(menu):
    for index in range(menu_count(menu)):
        text = ct.create_unicode_buffer(512)
        menu_string(menu, index, text, len(text), 0x400)  # MF_BYPOSITION
        yield index, text.value.replace("&", "")


def read_menu(key, file, background):
    folder, child, context, context2 = PTR(), PTR(), PTR(), PTR()
    item, parent = make_id(str(file)), make_id(str(file.parent))
    menu = function(USER.CreatePopupMenu, PTR)()
    try:
        assert item and parent and menu
        check(get_parent(item, iid("000214e6"), ct.byref(folder), ct.byref(child)))
        keys = PTR(int(key))
        # Zero selected children is important. A file selection hides failures
        # specific to Directory\Background, including empty cascading menus.
        data = Context(None, None, parent, folder, 0 if background else 1,
                       None if background else ct.addressof(child), None, 1, ct.addressof(keys))
        check(create_context(ct.byref(data), iid("000214e4"), ct.byref(context)))
        query_interface = method(context, 0, HRESULT, PTR, PTR)
        check(query_interface(context, iid("000214f4"), ct.byref(context2)))
        query_menu = method(context, 3, HRESULT, PTR, UINT, UINT, UINT, UINT)
        check(query_menu(context, menu, 0, 1, 0x6fff, 0))
        entries = {}
        for index, text in captions(menu):
            if not text.startswith("大狗 Office"):
                continue
            inner = submenu(menu, index)
            if inner:
                # IContextMenu2::HandleMenuMsg(WM_INITMENUPOPUP)
                initialize = method(context2, 6, HRESULT, UINT, PTR, PTR)
                check(initialize(context2, 0x117, inner, index))
                entries[text] = [name for _, name in captions(inner) if name]
            else:
                entries[text] = None
        return entries
    finally:
        function(USER.DestroyMenu, ct.c_int, PTR)(menu)
        for obj in [context2, context, folder]:
            if obj:
                method(obj, 2, UINT)(obj)  # Release
        for value in [item, parent]:
            if value:
                function(SHELL.ILFree, None, PTR)(value)


def run(folder):
    token = uuid.uuid4().hex
    base = "Software\\BigDogExplorerTests\\" + token
    file = folder / "合同.docx"
    shutil.copyfile(ROOT / "apps/shell/build/shell-new/blank.docx", file)
    try:
        for mode in ("full", "partial"):
            subprocess.run(
                ["node", "--import", "tsx", "-e", PROGRAM, str(folder / "bigdogoffice.exe"), token, mode],
                cwd=ROOT, timeout=45, check=True, creationflags=subprocess.CREATE_NO_WINDOW,
            )
            classes = base + "\\Classes\\"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, classes + r"SystemFileAssociations\.docx") as key:
                actions = read_menu(key, file, False)["大狗 Office"]
                assert actions and "转为 PDF" in actions, actions
                if mode == "partial":
                    assert actions == ["转为 PDF"], actions
                else:
                    assert {"AI 总结文档", "按项目提炼", "生成合订 PDF"} <= set(actions), actions
                    assert "按表头汇总" not in actions, actions
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, classes + r"Directory\Background") as key:
                visible = read_menu(key, file, True)
                expected = {"大狗 Office · 新建 Excel 工作簿"}
                if mode == "full":
                    expected.update(["大狗 Office · 新建 Word 文档", "大狗 Office · 新建 PPT 演示文稿"])
                assert set(visible) == expected and all(v is None for v in visible.values()), visible
            print(f"PASS {mode}: {len(actions)} document actions, {len(visible)} direct new-file actions")
    finally:
        if re.fullmatch(r"Software\\BigDogExplorerTests\\[0-9a-f]{32}", base):
            delete = function(ct.windll.advapi32.RegDeleteTreeW, HRESULT, PTR, ct.c_wchar_p)
            code = delete(PTR(-2147483647), base)  # HKEY_CURRENT_USER
            if code not in (0, 2):
                raise ct.WinError(code)


if __name__ == "__main__":
    check(ct.windll.ole32.CoInitializeEx(None, 2))
    try:
        with tempfile.TemporaryDirectory(prefix="bigdog-menu-") as temp:
            run(Path(temp).resolve())
    finally:
        ct.windll.ole32.CoUninitialize()
