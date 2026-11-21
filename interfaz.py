import threading
import webbrowser

from back.servidor_web import app


if __name__ == "__main__":
    direccion = "http://127.0.0.1:5000"
    threading.Timer(1.0, lambda: webbrowser.open(direccion)).start()
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True)
