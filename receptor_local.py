"""
Receptor local: recebe, de uma página aberta no navegador, os arquivos que o próprio site do tribunal entrega
(PDF/JSON) e os grava sem alteração numa pasta. Só aceita conexões do próprio computador (127.0.0.1).

Uso:   python receptor_local.py <pasta_destino> [porta]
A página envia:  POST http://127.0.0.1:<porta>/salvar?nome=<arquivo>   (corpo = conteúdo do arquivo)
"""
import os
import re
import sys
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer as HTTPServer

DESTINO = os.path.abspath(sys.argv[1])
PORTA = int(sys.argv[2]) if len(sys.argv) > 2 else 8765
os.makedirs(DESTINO, exist_ok=True)


class H(BaseHTTPRequestHandler):
    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", self.headers.get("Origin") or "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Access-Control-Allow-Private-Network", "true")

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.end_headers()

    def do_POST(self):
        q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        nome = re.sub(r"[^\w.\-]", "_", (q.get("nome") or ["sem_nome"])[0])
        corpo = self.rfile.read(int(self.headers.get("Content-Length") or 0))
        with open(os.path.join(DESTINO, nome), "wb") as f:
            f.write(corpo)
        print(f"salvo {nome} ({len(corpo)} bytes)", flush=True)
        self.send_response(200)
        self._cors()
        self.end_headers()
        self.wfile.write(b"ok")

    def log_message(self, *a):
        pass


HTTPServer(("127.0.0.1", PORTA), H).serve_forever()
