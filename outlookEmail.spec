# -*- mode: python ; coding: utf-8 -*-

import ast
import os
import sys
from pathlib import Path


project_root = Path(SPECPATH).resolve()
segments_root = project_root / "outlook_web" / "segments"

datas = [
    (str(project_root / "templates"), "templates"),
    (str(project_root / "static"), "static"),
    (str(project_root / "outlook_web" / "segments"), "outlook_web/segments"),
    (str(project_root / "VERSION"), "."),
    (str(project_root / "third_party" / "icloud-mail-LICENSE.txt"), "third_party"),
]


def collect_segment_hiddenimports():
    hidden = set()
    package_root = project_root / "outlook_web"
    for py_file in package_root.glob("*.py"):
        if py_file.stem != "__init__":
            hidden.add(f"outlook_web.{py_file.stem}")
    scan_files = list(segments_root.glob("*.py")) + list(package_root.glob("*.py"))
    for source_path in scan_files:
        tree = ast.parse(source_path.read_text(encoding="utf-8"), filename=str(source_path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name != "__future__":
                        hidden.add(alias.name)
            elif isinstance(node, ast.ImportFrom):
                if not node.module or node.module == "__future__":
                    continue
                if node.module == "web_outlook_app":
                    continue
                hidden.add(node.module)
                if node.module == "outlook_web":
                    for alias in node.names:
                        if alias.name != "*":
                            hidden.add(f"outlook_web.{alias.name}")
    hidden.add("outlook_web.runtime")
    hidden.add("outlook_web.windows_tray")
    hidden.add("tzdata")
    return sorted(hidden)


hiddenimports = collect_segment_hiddenimports()
app_version = (project_root / "VERSION").read_text(encoding="utf-8").strip()
codesign_identity = os.getenv("MACOS_CODESIGN_IDENTITY") or None
entitlements_file = os.getenv("MACOS_ENTITLEMENTS_FILE") or None


a = Analysis(
    ["web_outlook_app.py"],
    pathex=[str(project_root)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

if sys.platform == "darwin":
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="OutlookEmail",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=codesign_identity,
        entitlements_file=entitlements_file,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=True,
        upx_exclude=[],
        name="OutlookEmail",
    )
    app = BUNDLE(
        coll,
        name="OutlookEmail.app",
        icon=None,
        bundle_identifier="org.assast.outlookemail",
        info_plist={
            "CFBundleName": "OutlookEmail",
            "CFBundleDisplayName": "OutlookEmail",
            "CFBundleShortVersionString": app_version,
            "CFBundleVersion": app_version,
            "NSHighResolutionCapable": True,
        },
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name="OutlookEmail",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=codesign_identity,
        entitlements_file=entitlements_file,
    )
