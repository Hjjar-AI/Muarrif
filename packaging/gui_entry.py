"""Packaged desktop entry point and a hidden startup check for release builds."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

from profiles_gui import App, mp


def smoke_test(path):
    with TemporaryDirectory(prefix="muarrif-gui-smoke-") as workspace:
        mp.RECENT_FILE = Path(workspace) / "recent.json"
        app = App()
        app.withdraw()
        successful = False

        def loaded():
            nonlocal successful
            successful = len(app.source_info["workers"]) == 2 and mp.NAME_COL in app.headers
            app.notebook.select(3)
            app.quit()

        def show_error(method, title, message, **options):
            if sys.stderr is not None:
                print(message, file=sys.stderr)
            app.quit()

        app.dialog = show_error
        app.after(20000, app.quit)
        app.open_path(path, on_loaded=loaded)
        app.mainloop()
        app.destroy()
        return 0 if successful else 1


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--smoke-test":
        sys.exit(smoke_test(sys.argv[2]))
    App().mainloop()
