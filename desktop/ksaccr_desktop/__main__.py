"""Start the desktop application: ``python -m ksaccr_desktop --demo`` from the ``desktop`` folder (#695)."""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="ksaccr_desktop", description="K-SACCR desktop application")
    parser.add_argument("--demo", action="store_true", help="demonstration engine: invented figures, no workbook")
    parser.add_argument("--theme", default=None, help="the theme, Light or Dark (default: the one saved in the settings)")
    parser.add_argument("--size", metavar="WxH", help="window size, such as 1100x700")
    parser.add_argument("--settings", metavar="FILE", help="the settings file (default: the user's K-SACCR folder)")
    parser.add_argument("--check", action="store_true",
                        help="check that PySide6 can be imported and exit: 0 when it can, 2 with the report when it "
                             "cannot (the launcher Start-Desktop.cmd runs it first)")
    parser.add_argument("--screenshots", metavar="FOLDER",
                        help="with --demo: save one PNG per page after a demonstration run, and exit")
    parser.add_argument("--scale", metavar="FACTOR", default=None,
                        help="screen scale of the run, 1 to 4 (1.5 or 150%% is a high-DPI screen), in place of the "
                             "display's own; the files are named after the scale the window had")
    args = parser.parse_args(argv)

    # A failed Qt import is told as it is: the Python in use, the exception, what was found of PySide6 and the
    # next step (#1012), not "not installed" whatever the cause.
    from ksaccr_app import qt_import

    qt_report = qt_import.check_and_report()
    if qt_report is not None:
        print(qt_report)
        return 2
    if args.check:
        print("PySide6 can be imported: ready")
        return 0
    from ksaccr_app.app_settings import Settings, load_settings, settings_path
    from PySide6.QtCore import Qt, QTimer
    from PySide6.QtGui import QGuiApplication
    from PySide6.QtWidgets import QApplication

    from .demo import DemoEngine
    from .shell import SECTIONS, MainWindow
    from .shots import parse_scale, scale_environment, shot_name
    from .theme import apply_theme
    from .tokens import THEMES

    if args.theme is not None and args.theme not in THEMES:
        print(f"Unknown theme {args.theme!r}; one of {', '.join(THEMES)}.")
        return 2
    try:
        scale = parse_scale(args.scale) if args.scale is not None else 1.0
    except ValueError as error:
        print(error)
        return 2
    # Qt reads the factors when the application starts; the window then lays itself out as on that screen.
    if args.scale is not None:
        os.environ.update(scale_environment(scale))
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv[:1])
    app.setApplicationName("K-SACCR")
    # The settings are the user's own file; a demo started for screenshots leaves it alone (#950).
    settings_file = Path(args.settings) if args.settings else (None if args.screenshots else settings_path())
    settings, notes = (load_settings(settings_file) if settings_file is not None and settings_file.exists()
                       else (Settings(), []))
    # The saved theme, or the one of --theme, chosen as on the Application page and saved with the next change (#944).
    if args.theme is not None:
        settings.application.theme = args.theme
    tokens = THEMES[settings.application.theme]
    apply_theme(app, tokens)
    window = MainWindow(DemoEngine(step_delay_s=0.4 if not args.screenshots else 0.0) if args.demo else None,
                        demo=args.demo, tokens=tokens, settings=settings, settings_file=settings_file,
                        notes=notes)
    if args.size:
        width, height = (int(part) for part in args.size.lower().split("x"))
        window.resize(width, height)
    window.show()
    if args.screenshots:
        folder = Path(args.screenshots)
        folder.mkdir(parents=True, exist_ok=True)

        def shoot() -> None:
            window.start_run()
            while window.handle is not None and not window.handle.wait(0.05):
                app.processEvents()
            app.processEvents()
            # The name says the scale the pictures have, also when the display set it or Qt did not apply the request.
            actual = round(window.devicePixelRatioF(), 2)
            if args.scale is not None and actual != round(scale, 2):
                print(f"The window ran at scale {actual:g}, not {scale:g}; the files are named @{actual:g}x.")
            for number, (name, _) in enumerate(SECTIONS, start=1):
                window.show_page(number - 1)
                app.processEvents()
                window.grab().save(str(folder / shot_name(number, name, actual)))
            app.quit()

        QTimer.singleShot(300, shoot)
    return int(app.exec())


if __name__ == "__main__":
    sys.exit(main())
