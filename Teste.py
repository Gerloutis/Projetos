#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
launcher.py (robusto p/ Google Drive)
- Baixa um app.py remoto (Google Drive: confirmações, cookies, usercontent; ou URL direta)
- (Opcional) Verifica hash SHA256
- Executa o app baixado como subprocesso Python
- (Opcional) Fallback local
"""

import os
import re
import sys
import time
import hashlib
import tempfile
import subprocess

try:
    import requests
except ImportError:
    print("ERRO: 'requests' não instalado. Rode: pip install requests")
    sys.exit(1)

# --- CONFIGURAÇÃO -------------------------------------------------------------
# Use UMA fonte:
# 1) Google Drive: pode ser o ID OU o link completo do arquivo (não use link de pasta/atalho/Google Doc)
GDRIVE_FILE_ID_OR_LINK = "https://drive.usercontent.google.com/download?id=1pHdeTlVfsROLT1iYb7xbGtKMEnloFxcx&export=download&authuser=1&confirm=t&uuid=70084392-54cc-4575-a497-182654f01dfb&at=AN8xHopcb_oRPddqFtPeqBQETOp7%3A1758289203831"
# 2) URL direta (GitHub raw, servidor próprio). Se usar isso, deixe GDRIVE_FILE_ID_OR_LINK como está.
RAW_URL = None  # ex.: "https://raw.githubusercontent.com/usuario/repo/main/app.py"

# (Opcional) URL de texto contendo o SHA256 esperado (primeira “palavra” da linha)
SHA256_URL = None  # ex.: "https://example.com/app.py.sha256"

# (Opcional) app local de reserva
FALLBACK_LOCAL = None  # ex.: "fallback_app.py"

DOWNLOAD_TIMEOUT = 40
MAX_RETRIES = 3
# -----------------------------------------------------------------------------


# ========================= Funções utilitárias ===============================

def extract_gdrive_file_id(s: str) -> str | None:
    """
    Aceita ID puro ou links:
    - https://drive.google.com/file/d/ID/view
    - https://drive.google.com/open?id=ID
    - https://drive.google.com/uc?export=download&id=ID
    """
    if not s:
        return None
    s = s.strip()

    # Parece ID puro?
    if re.fullmatch(r"[A-Za-z0-9_-]{20,}", s):
        return s

    m = re.search(r"/d/([A-Za-z0-9_-]{20,})", s)
    if m:
        return m.group(1)

    m = re.search(r"[?&]id=([A-Za-z0-9_-]{20,})", s)
    if m:
        return m.group(1)

    return None


def save_stream_to_file(resp: requests.Response, dest_path: str) -> None:
    resp.raise_for_status()
    with open(dest_path, "wb") as f:
        for chunk in resp.iter_content(chunk_size=8192):
            if chunk:
                f.write(chunk)


def extract_confirm_token_from_html(html: str) -> str | None:
    # token em input hidden
    m = re.search(r'name="confirm"\s+value="([^"]+)"', html)
    if m:
        return m.group(1)
    # token em links
    m = re.search(r'confirm=([0-9A-Za-z_-]+)', html)
    if m:
        return m.group(1)
    return None


def find_drive_warning_cookie(cookies: requests.cookies.RequestsCookieJar) -> tuple[str, str] | None:
    """
    Alguns fluxos do Drive colocam o token em cookies 'download_warning_*'.
    Retorna (nome, valor) se achar.
    """
    for c in cookies:
        if c.name.startswith("download_warning"):
            return c.name, c.value
    return None


def try_drive_usercontent(sess: requests.Session, fid: str, dest_path: str, timeout: int) -> bool:
    """
    Tenta baixar direto pelo domínio drive.usercontent (rota nova do Drive).
    """
    url = "https://drive.usercontent.google.com/download"
    r = sess.get(url, params={"id": fid, "export": "download"}, stream=True, timeout=timeout, allow_redirects=True)
    ctype = r.headers.get("Content-Type", "").lower()
    if "text/html" in ctype:
        return False
    save_stream_to_file(r, dest_path)
    return True


def try_drive_uc_with_confirm(sess: requests.Session, fid: str, dest_path: str, timeout: int) -> bool:
    """
    Fluxo clássico:
    1) GET uc?export=download&id=...
    2) Se vier HTML, extrai 'confirm' do HTML OU do cookie download_warning_*
    3) GET novamente com 'confirm'
    """
    base = "https://drive.google.com/uc?export=download"

    # 1) Primeira tentativa
    r1 = sess.get(base, params={"id": fid}, stream=True, timeout=timeout)
    ctype1 = r1.headers.get("Content-Type", "").lower()

    if "text/html" not in ctype1:
        save_stream_to_file(r1, dest_path)
        return True

    text = r1.text
    # tenta token no HTML
    token_html = extract_confirm_token_from_html(text)

    # tenta token nos cookies
    token_cookie = None
    cookie_pair = find_drive_warning_cookie(sess.cookies)
    if cookie_pair:
        token_cookie = cookie_pair[1]

    token = token_html or token_cookie
    if not token:
        # Possíveis causas: sem permissão, quota estourada, link inválido/atalho
        # Vamos falhar e deixar o caller decidir nova rota
        return False

    # 2) Segunda chamada com token
    r2 = sess.get(base, params={"id": fid, "confirm": token}, stream=True, timeout=timeout)
    ctype2 = r2.headers.get("Content-Type", "").lower()
    if "text/html" in ctype2:
        return False
    save_stream_to_file(r2, dest_path)
    return True


def gdrive_download_robusto(file_id_or_link: str, dest_path: str,
                            timeout: int = 40, max_retries: int = 3) -> bool:
    """
    Pipeline robusto:
      - Extrai ID
      - Tenta usercontent
      - Tenta uc?export=download (+ confirm por HTML/cookie)
      - Repete até MAX_RETRIES
    """
    fid = extract_gdrive_file_id(file_id_or_link)
    if not fid:
        print("Link/ID do Drive inválido.")
        return False

    sess = requests.Session()

    for attempt in range(1, max_retries + 1):
        try:
            # 1) Tenta usercontent
            if try_drive_usercontent(sess, fid, dest_path, timeout):
                return True

            # 2) Tenta fluxo clássico com confirm
            if try_drive_uc_with_confirm(sess, fid, dest_path, timeout):
                return True

            # Se chegou aqui, recebemos HTML sem conseguir token
            print(f"[drive] tentativa {attempt}: recebi HTML e não consegui efetivar download (permissão/atalho/cota?).")
            if attempt < max_retries:
                time.sleep(1 + attempt)

        except Exception as e:
            print(f"[drive] tentativa {attempt} falhou: {e}")
            if attempt < max_retries:
                time.sleep(1 + attempt)

    return False


def download(url: str, dest_path: str, timeout: int = 40, max_retries: int = 3) -> bool:
    """
    Download genérico (não-Drive).
    """
    for attempt in range(1, max_retries + 1):
        try:
            with requests.get(url, stream=True, timeout=timeout, allow_redirects=True) as r:
                r.raise_for_status()
                if "text/html" in r.headers.get("Content-Type", "").lower():
                    # Conteúdo HTML indica que a URL não é um arquivo bruto
                    html = r.text[:220]
                    raise RuntimeError(f"Esperava arquivo, recebi HTML (trecho): {html!r}")
                save_stream_to_file(r, dest_path)
            return True
        except Exception as e:
            print(f"[download] tentativa {attempt} falhou: {e}")
            if attempt < max_retries:
                time.sleep(1 + attempt)
    return False


def sha256_of_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def read_remote_text(url: str, timeout: int = 10) -> str | None:
    try:
        r = requests.get(url, timeout=timeout)
        r.raise_for_status()
        return r.text.strip()
    except Exception as e:
        print(f"[read_remote_text] erro: {e}")
        return None


def run_python_file(path: str, args=None) -> int:
    cmd = [sys.executable, path] + (args or [])
    p = subprocess.Popen(cmd)
    p.wait()
    return p.returncode


# ================================ Main =======================================

def main():
    tmpdir = tempfile.mkdtemp(prefix="launcher_")
    target = os.path.join(tmpdir, "app.py")

    # Decide fonte
    if RAW_URL:
        url = RAW_URL
        print(f"Baixando {url} -> {target} ...")
        ok = download(url, target, timeout=DOWNLOAD_TIMEOUT, max_retries=MAX_RETRIES)
    elif GDRIVE_FILE_ID_OR_LINK and GDRIVE_FILE_ID_OR_LINK != "COLE_AQUI_O_ID_OU_LINK_DO_DRIVE":
        print(f"Baixando (Google Drive) -> {target} ...")
        ok = gdrive_download_robusto(GDRIVE_FILE_ID_OR_LINK, target,
                                     timeout=DOWNLOAD_TIMEOUT, max_retries=MAX_RETRIES)
    else:
        print("Nenhuma origem configurada. Defina RAW_URL ou GDRIVE_FILE_ID_OR_LINK.")
        sys.exit(2)

    if not ok:
        print("Falha no download.")
        if FALLBACK_LOCAL and os.path.exists(FALLBACK_LOCAL):
            print("Executando fallback local...")
            sys.exit(run_python_file(FALLBACK_LOCAL, args=sys.argv[1:]))
        sys.exit(2)

    # Validação SHA256 (opcional)
    if SHA256_URL:
        expected = read_remote_text(SHA256_URL)
        if not expected:
            print("Não consegui obter o SHA256 remoto; abortando por segurança.")
            sys.exit(4)
        expected = expected.split()[0]
        actual = sha256_of_file(target)
        if actual.lower() != expected.lower():
            print("ERRO: hash SHA256 divergente!")
            print(f"Esperado: {expected}\nAtual:    {actual}")
            if FALLBACK_LOCAL and os.path.exists(FALLBACK_LOCAL):
                print("Executando fallback local...")
                sys.exit(run_python_file(FALLBACK_LOCAL, args=sys.argv[1:]))
            sys.exit(3)
        else:
            print("Hash SHA256 conferido OK.")

    try:
        os.chmod(target, 0o755)
    except Exception:
        pass

    print("Executando o app baixado...")
    rc = run_python_file(target, args=sys.argv[1:])
    print(f"app.py terminou com código {rc}")
    sys.exit(rc)


if __name__ == "__main__":
    main()
