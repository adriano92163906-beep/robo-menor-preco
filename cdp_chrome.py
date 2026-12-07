"""
Conector mínimo com o Chrome do EMULADOR (Chrome DevTools Protocol), só com a biblioteca padrão do Python.

Como funciona:
  adb forward tcp:9222 localabstract:chrome_devtools_remote   (feito por abrir_chrome())
  -> o Python fala com a aba aberta no Chrome do emulador por websocket e roda JavaScript nela.
Quem acessa o site é o próprio Chrome do emulador (mesma sessão, mesma loja escolhida em "Retirar em").
"""
import base64
import json
import os
import socket
import struct
import subprocess
import time
import urllib.request

ADB = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Android", "Sdk", "platform-tools", "adb.exe")
PORTA = 9222


def adb(*args, timeout=30):
    return subprocess.run([ADB, *args], capture_output=True, text=True, timeout=timeout).stdout


def abrir_chrome():
    """Liga a porta de depuração do Chrome do emulador e devolve a lista de abas."""
    adb("forward", f"tcp:{PORTA}", "localabstract:chrome_devtools_remote")
    with urllib.request.urlopen(f"http://127.0.0.1:{PORTA}/json", timeout=10) as r:
        return json.loads(r.read().decode("utf-8"))


class Aba:
    """Uma aba do Chrome do emulador. Ex.: aba.js("document.title"), aba.ir(url)."""

    def __init__(self, ws_url, timeout=60):
        host, resto = ws_url.split("://", 1)[1].split("/", 1)
        h, p = host.split(":")
        self.sock = socket.create_connection((h, int(p)), timeout=timeout)
        chave = base64.b64encode(os.urandom(16)).decode()
        self.sock.sendall((f"GET /{resto} HTTP/1.1\r\nHost: {host}\r\nUpgrade: websocket\r\nConnection: Upgrade\r\n"
                           f"Sec-WebSocket-Key: {chave}\r\nSec-WebSocket-Version: 13\r\n\r\n").encode())
        resp = b""
        while b"\r\n\r\n" not in resp:
            resp += self.sock.recv(4096)
        if b" 101 " not in resp.split(b"\r\n", 1)[0]:
            raise RuntimeError("o Chrome do emulador recusou a conexão: " + resp[:200].decode(errors="ignore"))
        self._buf = resp.split(b"\r\n\r\n", 1)[1]
        self._id = 0

    # ---- websocket (texto, com máscara do cliente)
    def _enviar(self, txt):
        dado = txt.encode("utf-8")
        cab = bytearray([0x81])
        n = len(dado)
        if n < 126:
            cab.append(0x80 | n)
        elif n < 65536:
            cab += bytes([0x80 | 126]) + struct.pack(">H", n)
        else:
            cab += bytes([0x80 | 127]) + struct.pack(">Q", n)
        mascara = os.urandom(4)
        self.sock.sendall(bytes(cab) + mascara + bytes(b ^ mascara[i % 4] for i, b in enumerate(dado)))

    def _ler(self, n):
        while len(self._buf) < n:
            parte = self.sock.recv(1 << 16)
            if not parte:
                raise ConnectionError("conexão com o Chrome do emulador caiu")
            self._buf += parte
        d, self._buf = self._buf[:n], self._buf[n:]
        return d

    def _receber(self):
        msg = b""
        while True:
            b1, b2 = self._ler(2)
            fim, op, n = b1 & 0x80, b1 & 0x0F, b2 & 0x7F
            if n == 126:
                n = struct.unpack(">H", self._ler(2))[0]
            elif n == 127:
                n = struct.unpack(">Q", self._ler(8))[0]
            dado = self._ler(n)
            if op == 0x9:          # ping -> ignora
                continue
            msg += dado
            if fim:
                return msg.decode("utf-8", errors="replace")

    def cmd(self, metodo, **params):
        self._id += 1
        meu = self._id
        self._enviar(json.dumps({"id": meu, "method": metodo, "params": params}))
        while True:
            r = json.loads(self._receber())
            if r.get("id") == meu:
                if "error" in r:
                    raise RuntimeError(f"{metodo}: {r['error']}")
                return r.get("result", {})

    def eventos(self, segundos):
        """Lê os eventos que o Chrome mandar durante alguns segundos (ex.: Network.requestWillBeSent)."""
        fim, out = time.time() + segundos, []
        self.sock.settimeout(0.5)
        try:
            while time.time() < fim:
                try:
                    out.append(json.loads(self._receber()))
                except socket.timeout:
                    continue
        finally:
            self.sock.settimeout(60)
        return [e for e in out if "method" in e]

    def js(self, expressao, esperar=True):
        """Roda JavaScript na página e devolve o valor (await funciona)."""
        r = self.cmd("Runtime.evaluate", expression=expressao, awaitPromise=esperar, returnByValue=True)
        if r.get("exceptionDetails"):
            raise RuntimeError("erro no JavaScript: " + json.dumps(r["exceptionDetails"])[:500])
        return r.get("result", {}).get("value")

    def ir(self, url, espera=30):
        """Abre a URL na aba e espera a página terminar de carregar."""
        self.cmd("Page.navigate", url=url)
        t0 = time.time()
        time.sleep(1.5)
        while time.time() - t0 < espera:
            try:
                if self.js("document.readyState") == "complete":
                    return True
            except Exception:
                pass
            time.sleep(0.5)
        return False

    def fechar(self):
        try:
            self.sock.close()
        except Exception:
            pass


def primeira_aba(trecho_url=""):
    abas = [a for a in abrir_chrome() if a.get("type") == "page" and trecho_url in a.get("url", "")]
    if not abas:
        raise RuntimeError("não achei a aba do Chrome no emulador — abra o Chrome no emulador primeiro")
    return Aba(abas[0]["webSocketDebuggerUrl"])
