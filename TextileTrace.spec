# 打包：pyinstaller TextileTrace.spec --noconfirm
import sys
from PyInstaller.utils.hooks import collect_all

datas = [("服饰色彩自动填表.pyw", "."), ("assets", "assets")]
binaries = []
hiddenimports = ["textile_color_extract"]
for pkg in ("customtkinter", "tkinterdnd2", "skimage", "sklearn", "rembg", "onnxruntime", "pymatting"):
    try:
        d, b, h = collect_all(pkg)
    except Exception:
        continue
    datas += d
    binaries += b
    hiddenimports += h

a = Analysis(
    ["main.py"],
    pathex=["."],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["matplotlib", "IPython", "pytest"],
    # PyInstaller 编译的字节码下 scipy.stats 导入会报 NameError: obj，改为收集源码
    module_collection_mode={"scipy.stats": "py"},
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name="服饰色彩自动填表",
    console=False,
    icon="assets/icon.ico",
)
coll = COLLECT(exe, a.binaries, a.datas, name="服饰色彩自动填表")

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="服饰色彩自动填表.app",
        icon="assets/icon.icns",
        bundle_identifier="com.textiletrace.colorfill",
        info_plist={"NSHighResolutionCapable": True},
    )
