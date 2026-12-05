"""
Точка входа собранного приложения (OzonReportX.app / OzonReportX.exe), см. packaging/build.py.

Без аргументов открывает окно программы. С путём к скрипту (`OzonReportX scripts/Monthly_sales_report.py --month 9 …`)
выполняет этот скрипт так, как его выполнил бы python: в сборке нет отдельного интерпретатора,
и приложение запускает свои скрипты этим же файлом (app_paths.script_command).
"""

import multiprocessing
import os
import runpy
import sys
from pathlib import Path


def _utf8_stream(stream, fd):
    """Use the pipes supplied by the parent even with the Windows GUI bootloader."""
    if os.name == "nt" and getattr(sys, "frozen", False):
        import _winapi
        import msvcrt

        mode = "r" if fd == 0 else "w"
        standard_handles = (_winapi.STD_INPUT_HANDLE, _winapi.STD_OUTPUT_HANDLE, _winapi.STD_ERROR_HANDLE)
        try:
            inherited = _winapi.GetStdHandle(standard_handles[fd])
            process = _winapi.GetCurrentProcess()
            duplicate = _winapi.DuplicateHandle(process, inherited, process, 0, False, _winapi.DUPLICATE_SAME_ACCESS)
            flags = os.O_BINARY | (os.O_RDONLY if fd == 0 else os.O_WRONLY)
            try:
                descriptor = msvcrt.open_osfhandle(duplicate, flags)
            except OSError:
                _winapi.CloseHandle(duplicate)
                raise
            return open(descriptor, mode, encoding="utf-8", errors="replace", buffering=1)
        except OSError:
            return open(os.devnull, mode, encoding="utf-8")
    if stream is None:
        return open(os.devnull, "r" if fd == 0 else "w", encoding="utf-8")
    try:
        stream.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    except (AttributeError, ValueError):
        pass
    return stream


def run_script(path: str, args: list[str]) -> None:
    sys.stdin = _utf8_stream(sys.stdin, 0)
    sys.stdout = _utf8_stream(sys.stdout, 1)
    sys.stderr = _utf8_stream(sys.stderr, 2)
    script = Path(path).resolve()
    sys.argv = [str(script), *args]
    sys.path[:0] = [str(script.parent), str(script.parent.parent)]
    runpy.run_path(str(script), run_name="__main__")


def run_app() -> None:
    from scripts.app_paths import DATA_ROOT

    DATA_ROOT.mkdir(parents=True, exist_ok=True)
    os.chdir(DATA_ROOT)
    # Скрипты, запущенные из окна, работают с той же папкой, даже если в «Настройках» уже выбрали другую
    # (она действует со следующего запуска программы).
    os.environ["OZONREPORTX_HOME"] = str(DATA_ROOT)
    import flet as ft
    import app_flet

    ft.run(app_flet.main)


if __name__ == "__main__":
    multiprocessing.freeze_support()
    if len(sys.argv) > 1 and sys.argv[1].endswith(".py"):
        run_script(sys.argv[1], sys.argv[2:])
    else:
        run_app()
