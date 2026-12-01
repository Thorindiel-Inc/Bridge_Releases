"""Start the N-M check window without a console (pythonw). Started by the macro module NM_KONTROL:

    <tool>\\.venv\\Scripts\\pythonw.exe <tool>\\nm_window.pyw --args-file <UTF-8 list of workbooks>

An error is written to %LOCALAPPDATA%\\nm_check\\last_error.txt and shown in a message box.
"""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)


def _fail(text):
    d = os.path.join(os.environ.get("LOCALAPPDATA", HERE), "nm_check")
    log = os.path.join(d, "last_error.txt")
    try:
        os.makedirs(d, exist_ok=True)
        with open(log, "w", encoding="utf-8") as fh:
            fh.write(text)
    except Exception:
        log = "(yazılamadı)"
    if "--hidden" in sys.argv:          # scripted test: no message box, the log is enough
        return
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, "N-M penceresi açılamadı.\n\n" + text.strip().splitlines()[-1]
                                         + "\n\nAyrıntı: " + log, "N-M kontrolü", 0x10)
    except Exception:
        pass


if __name__ == "__main__":
    try:
        from nm_check.window import main
        sys.exit(main(sys.argv[1:]))
    except SystemExit:
        raise
    except BaseException:
        _fail(traceback.format_exc())
        sys.exit(1)
