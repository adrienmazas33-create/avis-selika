# Serveur de la version d'essai (complément « Avis Sélika (essai local) ») : http://localhost:8765, sans cache.
# Lancement : python3 essais/serveur_essai.py   (depuis le dossier avis-selika)
import http.server, os
os.chdir(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
class H(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')
        super().end_headers()
    def log_message(self, *a): pass
http.server.ThreadingHTTPServer(('127.0.0.1', 8765), H).serve_forever()
