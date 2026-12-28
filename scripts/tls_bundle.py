"""Проверка сертификата сервера в разных компаниях. Сама проверка никогда не отключается.

Доверяем трём источникам: публичным центрам (certifi), тем, кому доверяет Windows или Linux (туда
администратор ставит внутренний центр компании; связку ключей macOS не читаем), и файлу из init --ca-file.
Если сервер не отдаёт промежуточные сертификаты, они скачиваются по адресу из самого сертификата (AIA) и попадают в доверенные
только после того, как путь от сервера до доверенного корня проверен криптографически.
"""

import os
import re
import socket
import ssl
import time
import urllib.request
import warnings
from pathlib import Path

import certifi
from cryptography import x509
from cryptography.hazmat.primitives.serialization import Encoding
from cryptography.x509.oid import AuthorityInformationAccessOID, ExtensionOID
from cryptography.x509.verification import PolicyBuilder, Store, VerificationError

PORT = 443
COMPANY_CA = "company-ca.pem"  # сюда копирует сертификат init --ca-file
# Списки доверенных центров Linux, куда администратор добавляет внутренний.
SYSTEM_FILES = ("/etc/ssl/certs/ca-certificates.crt", "/etc/pki/tls/certs/ca-bundle.crt")
SERVER_AUTH = "1.3.6.1.5.5.7.3.1"
MAX_DEPTH = 5
MAX_BYTES = 200_000


def handshake_error(host, ca_file):
    """None - сервер прошёл проверку, иначе причина отказа."""
    try:
        with socket.create_connection((host, PORT), timeout=20) as raw:
            with ssl.create_default_context(cafile=str(ca_file)).wrap_socket(raw, server_hostname=host):
                return None
    except ssl.SSLCertVerificationError as error:
        return error


def fetch_leaf(host):
    """Сертификат сервера. Соединение без проверки, данные по нему не передаются."""
    return x509.load_pem_x509_certificate(ssl.get_server_certificate((host, PORT), timeout=20).encode())


def download(url):
    if not url.lower().startswith(("http://", "https://")):
        raise ValueError(f"Неожиданный адрес сертификата: {url}")
    with urllib.request.urlopen(url, timeout=20) as response:
        return response.read(MAX_BYTES)


def _issuer_url(cert):
    try:
        access = cert.extensions.get_extension_for_oid(ExtensionOID.AUTHORITY_INFORMATION_ACCESS).value
    except x509.ExtensionNotFound:
        return None
    # Внутренний центр Windows первым часто пишет адрес ldap://, скачать можно только с веб-адреса.
    return next((d.access_location.value for d in access
                 if d.access_method == AuthorityInformationAccessOID.CA_ISSUERS
                 and str(d.access_location.value).lower().startswith(("http://", "https://"))), None)


def collect_intermediates(leaf, fetch=download):
    """Скачанное здесь ещё не доверенное: его проверяет verified_path."""
    chain, current = [], leaf
    for _ in range(MAX_DEPTH):
        url = _issuer_url(current)
        if not url:
            break
        data = fetch(url)
        load = x509.load_pem_x509_certificate if data.startswith(b"-----") else x509.load_der_x509_certificate
        current = load(data)
        chain.append(current)
        if current.issuer == current.subject:
            break
    return chain


def verified_path(leaf, intermediates, roots, host):
    """Путь [сервер, ..., корень]. Бросает исключение, если до доверенного корня его нет."""
    verifier = PolicyBuilder().store(Store(roots)).build_server_verifier(x509.DNSName(host))
    return verifier.verify(leaf, intermediates)


def _windows_roots():
    """Корни из хранилища Windows, которым разрешено подтверждать серверы."""
    return [ssl.DER_cert_to_PEM_cert(data).encode() for data, kind, trust in ssl.enum_certificates("ROOT")
            if kind == "x509_asn" and (trust is True or SERVER_AUTH in trust)]


def trusted_pem(home):
    """Все, кому доверяем, одним списком PEM."""
    parts = [Path(certifi.where()).read_bytes()]
    if os.name == "nt":
        parts += _windows_roots()
    system = ssl.get_default_verify_paths().cafile
    for path in dict.fromkeys([system, *SYSTEM_FILES, home / COMPANY_CA]):
        if path and Path(path).is_file():
            parts.append(Path(path).read_bytes())
    return b"\n".join(parts) + b"\n"


def load_roots(pem):
    roots = []
    with warnings.catch_warnings():  # в наборах корней есть старые сертификаты с предупреждениями
        warnings.simplefilter("ignore")
        for block in re.findall(rb"-----BEGIN CERTIFICATE-----.+?-----END CERTIFICATE-----", pem, re.DOTALL):
            try:
                roots.append(x509.load_pem_x509_certificate(block))
            except ValueError:  # один испорченный корень на компьютере не должен мешать остальным
                continue
    return roots


def _names(cert):
    try:
        names = cert.extensions.get_extension_for_class(x509.SubjectAlternativeName).value
    except (x509.ExtensionNotFound, ValueError):
        return []
    return names.get_values_for_type(x509.DNSName)


def _replace(draft, target):
    """Windows не даёт заменить файл, пока его читает другой вызов: повторяем."""
    for _ in range(50):
        try:
            return os.replace(draft, target)
        except PermissionError:
            time.sleep(0.1)
    return os.replace(draft, target)


def _refusal(host, cached, pem):
    """Сохраняет список доверенных, если с ним сервер проходит проверку. Иначе возвращает причину отказа."""
    draft = cached.with_name(f"{cached.name}.{os.getpid()}")  # рядом может работать другой вызов
    draft.write_bytes(pem)
    try:
        error = handshake_error(host, draft)
        if error is None:
            _replace(draft, cached)
        return error
    finally:
        draft.unlink(missing_ok=True)


def _advice(host, leaf, error):
    """Что сказать человеку. Коды - из OpenSSL (X509_V_ERR_*)."""
    start = f"Сертификат сервера {host} не прошёл проверку, пароль не отправлен. "
    names = f"Он выписан на: {', '.join(_names(leaf)) or 'имя не указано'}. "
    if error.verify_code in (9, 10):
        return start + ("Его срок ещё не начался или уже вышел. Проверь дату на компьютере; если она верна, "
                        "сертификат обновляет администратор почты.")
    if error.verify_code == 62:
        return start + names + "Это другое имя: уточни адрес сервера и исправь --server."
    if error.verify_code in (18, 19, 20, 21):
        return start + names + ("Другое имя - исправь --server. Имя то же - сертификат выпустил внутренний центр "
                                "компании: возьми у администратора файл корневого сертификата и выполни init "
                                "с --ca-file.")
    return start + (f"Причина: {error.verify_message}. Python 3.13 и новее проверяет сертификаты компаний строже: "
                    "поставь Python 3.12 и повтори install с ним или попроси администратора перевыпустить сертификат.")


def ensure_bundle(host, home):
    """Файл доверенных корней, с которым сервер проходит проверку."""
    cached = home / "ca-bundle.pem"
    for candidate in (cached, Path(certifi.where())):
        if candidate.exists() and handshake_error(host, candidate) is None:
            return candidate
    home.mkdir(parents=True, exist_ok=True)
    pem = trusted_pem(home)
    error = _refusal(host, cached, pem)
    if error is None:
        return cached
    leaf = fetch_leaf(host)
    try:
        path = verified_path(leaf, collect_intermediates(leaf), load_roots(pem), host)
        error = _refusal(host, cached, pem + b"".join(cert.public_bytes(Encoding.PEM) for cert in path[1:-1]))
        if error is None:
            return cached
    except (VerificationError, ValueError, OSError):  # цепочку не собрать, причина уже известна
        pass
    raise ssl.SSLCertVerificationError(_advice(host, leaf, error))
