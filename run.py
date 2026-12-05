# -*- coding: utf-8 -*-
"""
Запуск приложения «Ведомость вызывных листов».

Использование:
  D:\\AI-Tools\\data-analytics\\Scripts\\python.exe run.py [порт]

По умолчанию порт 8765. Приложение слушает только 127.0.0.1 (локально).
Открыть в браузере: http://127.0.0.1:8765/
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import tornado.ioloop
from app.server import make_app


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8765
    app = make_app()
    app.listen(port, address="127.0.0.1")
    print(f"Ведомость вызывных листов: http://127.0.0.1:{port}/")
    print("Остановка: Ctrl+C")
    try:
        tornado.ioloop.IOLoop.current().start()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()