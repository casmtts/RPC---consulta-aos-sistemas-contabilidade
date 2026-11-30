"""
Le UNICAMENTE os dois cookies de sessao do sistema em navegadores Chromium
(macOS): Brave, Google Chrome, Microsoft Edge, Vivaldi e Chromium:
  - __Secure-DA : token JWT de autenticacao
  - JSESSIONID  : sessao JSF (guarda o perfil selecionado no servidor)

Ambos sao necessarios: sem o JSESSIONID o site nao reconhece o perfil e a
pesquisa e redirecionada para uma pagina com erro 403.

Escopo de seguranca (principio do menor privilegio):
  - Nenhuma copia do banco de cookies e gravada em disco (abertura somente-leitura).
  - A consulta SQL filtra por NOMES exatos e HOST exato — nenhum outro cookie
    e lido, nem mesmo de outros subdominios.
  - Nenhum historico, favorito, senha, configuracao ou dado de outro site e
    acessado.
  - A chave do Keychain e lida apenas do item de "Safe Storage" do navegador
    detectado e fica somente na memoria; nunca e gravada nem exibida.
  - Os valores sao usados apenas para autenticar as consultas ao sistema de
    debitos; nada e enviado a terceiros.

Nao altera o perfil do navegador nem a sessao aberta.
"""

from __future__ import annotations

import base64
import hashlib
import json
import sqlite3
import subprocess
import time
from pathlib import Path

from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes

# Cache da chave do Keychain para evitar derivacao repetida (pbkdf2 e demorado).
# O Keychain do macOS pode demorar 500ms-2s para responder, e pbkdf2 (~1s).
# Com cache de 300s, a chave e derivada apenas no inicio da sessao de consulta.
_chave_cache: bytes | None = None
_chave_cache_time: float = 0.0
_chave_cache_servico: str = ""
_CACHE_TTL = 300  # 5 minutos

# Navegadores Chromium suportados no macOS: nome, caminho do banco de cookies
# (relativo a ~/Library/Application Support) e item correspondente no Keychain.
_NAVEGADORES = (
    ("Brave", "BraveSoftware/Brave-Browser/Default/Cookies", "Brave Safe Storage"),
    ("Google Chrome", "Google/Chrome/Default/Cookies", "Chrome Safe Storage"),
    ("Microsoft Edge", "Microsoft Edge/Default/Cookies", "Microsoft Edge Safe Storage"),
    ("Vivaldi", "Vivaldi/Default/Cookies", "Vivaldi Safe Storage"),
    ("Chromium", "Chromium/Default/Cookies", "Chromium Safe Storage"),
)
ULTIMO_NAVEGADOR: str = ""

# Unicos registros que este modulo esta autorizado a acessar.
_HOST = "santanadoaraguaia-pa.desenvolvecidade.com.br"
_NOMES = ("__Secure-DA", "JSESSIONID")

# Dominios/paths usados ao injetar os cookies no navegador do Playwright.
DOMINIO_JWT = ".desenvolvecidade.com.br"
DOMINIO_SESSAO = "santanadoaraguaia-pa.desenvolvecidade.com.br"


def _chave_derivada(servico: str) -> bytes:
    """Le o item indicado do Keychain e deriva a chave em memoria."""
    global _chave_cache, _chave_cache_time, _chave_cache_servico
    now = time.time()
    if (
        _chave_cache is not None
        and _chave_cache_servico == servico
        and (now - _chave_cache_time) < _CACHE_TTL
    ):
        return _chave_cache
    senha = subprocess.check_output(
        ["security", "find-generic-password", "-ws", servico],
        text=True,
    ).strip()
    _chave_cache = hashlib.pbkdf2_hmac(
        "sha1", senha.encode(), b"saltysalt", 1003, 16
    )
    _chave_cache_time = now
    _chave_cache_servico = servico
    return _chave_cache


def _descriptografar(valor: bytes, chave: bytes) -> str:
    """Descriptografa um valor de cookie v10/v11 do Chromium no macOS."""
    if not valor or valor[:3] not in (b"v10", b"v11"):
        return ""
    bruto = valor[3:]
    if len(bruto) < 48:
        return ""
    iv, corpo = bruto[16:32], bruto[32:]
    # O Chromium exige que o corpo seja múltiplo de 16 bytes (blocos AES).
    corpo = corpo[: len(corpo) // 16 * 16]
    if not corpo:
        return ""
    dec = Cipher(algorithms.AES(chave), modes.CBC(iv)).decryptor()
    claro = dec.update(corpo) + dec.finalize()
    if not claro:
        return ""
    # Valida o padding PKCS#7: sem isso, um byte 0 ou dados corrompidos
    # geram cookies inválidos e falhas de sessão silenciosas.
    padding = claro[-1]
    if not 1 <= padding <= 16 or padding > len(claro):
        return ""
    if any(byte != padding for byte in claro[-padding:]):
        return ""
    return claro[:-padding].decode("utf-8", errors="replace")


def _ler_cookies(caminho_db: Path, chave: bytes) -> dict[str, str]:
    """Le e descriptografa os cookies do host em um banco Chromium."""
    # Conexao somente-leitura; nenhum dado e copiado ou gravado.
    con = sqlite3.connect(f"file:{caminho_db}?mode=ro", uri=True)
    try:
        con.execute("PRAGMA query_only=ON")
        # O host pode aparecer como nome exato ou como dominio (com ponto
        # inicial), dependendo de como o cookie foi gravado pelo navegador.
        registros = con.execute(
            "SELECT name, value, encrypted_value, host_key FROM cookies "
            "WHERE host_key IN (?, ?) AND name IN (?, ?) "
            "ORDER BY CASE WHEN host_key=? THEN 0 ELSE 1 END",
            (_HOST, "." + _HOST, *_NOMES, _HOST),
        ).fetchall()
    finally:
        con.close()

    # Um mesmo nome pode existir nos dois hosts. O SQL já coloca o host
    # exato primeiro: o PRIMEIRO valor válido vence. Sobrescrever com o
    # registro do domínio com ponto poderia trocar o JSESSIONID por uma
    # sessão diferente (de outro contribuinte).
    encontrados: dict[str, tuple[str, bytes]] = {}
    for nome, valor_texto, valor_criptografado, _host_key in registros:
        if nome in encontrados:
            continue
        if valor_texto or valor_criptografado:
            encontrados[nome] = (valor_texto, valor_criptografado or b"")

    # O JSESSIONID é criado pelo site ao abrir a home: exigir os dois
    # cookies rejeitava sessão válida com apenas o JWT.
    resultado: dict[str, str] = {}
    for nome in _NOMES:
        valor_texto, valor_criptografado = encontrados.get(nome, ("", b""))
        valor = valor_texto.strip() if valor_texto else ""
        if not valor:
            valor = _descriptografar(valor_criptografado, chave)
        if valor:
            resultado[nome] = valor
    if "__Secure-DA" not in resultado:
        raise RuntimeError(
            "Cookie __Secure-DA nao encontrado. "
            "Verifique se a aba do sistema esta aberta e logada."
        )
    jwt = resultado["__Secure-DA"]
    if not jwt.startswith("eyJ") or jwt.count(".") != 2:
        raise RuntimeError("Cookie __Secure-DA nao e um token de sessao valido.")
    return resultado


def buscar_cookies_no_brave() -> dict[str, str]:
    """Retorna os cookies de sessao do primeiro navegador Chromium logado.

    Tenta Brave, Chrome, Edge, Vivaldi e Chromium (nessa ordem), usando o
    banco de cookies e o item do Keychain de cada um. O nome do navegador
    usado fica em ``ULTIMO_NAVEGADOR``.
    """
    global ULTIMO_NAVEGADOR
    tentados: list[str] = []
    erros: list[str] = []
    raiz = Path.home() / "Library/Application Support"
    for nome, relativo, servico in _NAVEGADORES:
        caminho_db = raiz / relativo
        if not caminho_db.exists():
            continue
        tentados.append(nome)
        try:
            chave = _chave_derivada(servico)
            resultado = _ler_cookies(caminho_db, chave)
            ULTIMO_NAVEGADOR = nome
            return resultado
        except Exception as exc:  # noqa: BLE001
            erros.append(f"{nome}: {exc}")
    detalhe = "; ".join(erros) if erros else "nenhum navegador Chromium encontrado"
    raise RuntimeError(
        "Nao foi possivel ler os cookies de sessao. "
        f"Verificados: {', '.join(tentados) or 'nenhum'}. {detalhe}"
    )


# Alias com nome generico (o historico manteve "brave" no nome da funcao).
buscar_cookies_do_navegador = buscar_cookies_no_brave


def segundos_para_expirar(jwt: str) -> int | None:
    """Segundos restantes da claim 'exp' do JWT (sem verificar assinatura).

    Usado apenas para decidir quando reler o cookie do Brave e avisar o
    usuario; a validacao definitiva e feita pelo servidor.
    """
    try:
        parte = jwt.split(".")[1]
        parte += "=" * (-len(parte) % 4)
        dados = json.loads(base64.urlsafe_b64decode(parte).decode("utf-8"))
        return int(dados["exp"]) - int(time.time())
    except Exception:  # noqa: BLE001
        return None
