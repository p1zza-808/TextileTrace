import os
import runpy
import sys

BASE = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def run_worker():
    for name, fd in (("stdout", 1), ("stderr", 2)):
        stream = getattr(sys, name)
        if stream is None:
            try:
                setattr(sys, name, open(fd, "w", encoding="utf-8", buffering=1, closefd=False))
            except OSError:
                setattr(sys, name, open(os.devnull, "w"))
        else:
            stream.reconfigure(encoding="utf-8", line_buffering=True)
    sys.argv = [sys.argv[0]] + sys.argv[2:]
    import textile_color_extract
    textile_color_extract.main()


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--worker":
        run_worker()
    else:
        if not getattr(sys, "frozen", False):
            os.chdir(BASE)
        runpy.run_path(os.path.join(BASE, "服饰色彩自动填表.pyw"), run_name="__main__")
