# -*- coding: utf-8 -*-
"""Эмулятор Ф7: запуск.

python emulator/run.pyw [--no-browser] [--port N]

Ошибки пишутся в logs/emulator_*.log рядом с программой.
"""

import os
import sys
import traceback

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
sys.path.insert(0, ROOT)


def _log_path():
    try:
        from core.paths import app_dir
        d = os.path.join(app_dir(os.path.abspath(__file__)), 'logs')
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, 'emulator_%s.log'
                            % __import__('datetime').datetime.now()
                            .strftime('%Y%m%d_%H%M%S'))
    except Exception:
        import tempfile
        return os.path.join(tempfile.gettempdir(), 'f7_emulator.log')


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('--no-browser', action='store_true')
    ap.add_argument('--host', default='127.0.0.1')
    ap.add_argument('--port', type=int, default=None)
    args = ap.parse_args()

    from emulator.server import serve
    if args.port:
        from http.server import ThreadingHTTPServer
        from emulator.server import Handler
        httpd = ThreadingHTTPServer((args.host, args.port), Handler)
        url = 'http://%s:%d/' % (args.host, args.port)
        print(url, flush=True)
        if not args.no_browser:
            import webbrowser
            webbrowser.open(url)
        httpd.serve_forever()
        return 0
    serve(open_browser=not args.no_browser)
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except Exception:
        log = _log_path()
        with open(log, 'w', encoding='utf-8') as fh:
            fh.write(traceback.format_exc())
        try:
            import tkinter.messagebox as mb
            mb.showerror('Эмулятор Ф7',
                         'Не удалось запустить эмулятор.\nПодробности: ' + log)
        except Exception:
            pass
        sys.exit(1)
