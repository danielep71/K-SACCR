"""Start the desktop application: ``python -m ksaccr_desktop --demo`` from the ``desktop`` folder (#695)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="ksaccr_desktop", description="K-SACCR desktop application")
    parser.add_argument("--demo", action="store_true", help="demonstration engine: invented figures, no workbook")
    parser.add_argument("--theme", default="Light", help="the theme (Light)")
    parser.add_argument("--size", metavar="WxH", help="window size, such as 1100x700")
    parser.add_argument("--screenshots", metavar="FOLDER", help="save one PNG per page after a demo run, and exit")
    args = parser.parse_args(argv)

    try:
        from PySide6.QtCore import Qt, QTimer
        from PySide6.QtGui import QGuiApplication
        from PySide6.QtWidgets import QApplication
    except ImportError:
        print("PySide6 is not installed: python -m pip install PySide6")
        return 2
    from .demo import DemoEngine
    from .shell import SECTIONS, MainWindow
    from .stylesheet import build_stylesheet
    from .tokens import THEMES

    if args.theme not in THEMES:
        print(f"Unknown theme {args.theme!r}; one of {', '.join(THEMES)}.")
        return 2
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv[:1])
    app.setApplicationName("K-SACCR")
    tokens = THEMES[args.theme]
    app.setStyleSheet(build_stylesheet(tokens))
    # Without --demo no engine is configured yet: the Settings page that chooses the workbook is #871.
    window = MainWindow(DemoEngine(step_delay_s=0.4 if not args.screenshots else 0.0) if args.demo else None,
                        demo=args.demo, tokens=tokens)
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
            for number, (name, _, _) in enumerate(SECTIONS, start=1):
                window.show_page(number - 1)
                app.processEvents()
                window.grab().save(str(folder / f"{number:02d}-{name.lower().replace(' ', '-')}.png"))
            app.quit()

        QTimer.singleShot(300, shoot)
    return int(app.exec())


if __name__ == "__main__":
    sys.exit(main())
