# exeの作り方。build_exe.bat から使う。
import os
import sys

ROOT = SPECPATH
# https と lxml に必要なDLLを、Anacondaから見つけられるようにする
os.environ["PATH"] = os.path.join(sys.prefix, "Library", "bin") + os.pathsep + os.environ["PATH"]
a = Analysis([os.path.join(ROOT, os.environ.get("OT_ENTRY", "optics_topics.py"))], pathex=[ROOT],
             datas=[(os.path.join(ROOT, n), ".") for n in ("rules.md", "render.ps1", "template.pptx")],
             excludes=["numpy", "pandas", "PIL", "matplotlib", "scipy", "IPython", "PyQt5", "notebook",
                       "pytest", "setuptools", "pkg_resources", "html5lib", "chardet", "cchardet",
                       "win32api", "win32com", "win32evtlog", "win32evtlogutil", "pywintypes", "pythoncom"])
# Windows 10以降に元からあるDLLは入れない
a.binaries = [b for b in a.binaries if not b[0].lower().startswith(("api-ms-win-", "ucrtbase"))]
exe = EXE(PYZ(a.pure), a.scripts, [], exclude_binaries=True, name="Optics_Topics", console=False, upx=False)
COLLECT(exe, a.binaries, a.zipfiles, a.datas, upx=False, name="Optics_Topics")
