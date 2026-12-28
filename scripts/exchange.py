#!/usr/bin/env python3
"""Свой ящик Exchange: календарь, адресная книга и почта через EWS.

Настройки лежат в профиле вне навыка, пароль в нём не хранится.
Коды выхода: 0 - готово, 1 - сбой операции, 2 - настройка или аргументы,
3 - отказ во входе, повторять нельзя.
"""

import argparse
import datetime as dt
import json
import os
import re
import subprocess
import ssl
import sys
import time
from pathlib import Path
from urllib.parse import urlsplit

SCRIPTS = Path(__file__).resolve().parent
SKILL = SCRIPTS.parent
KEYRING_SERVICE = "exchange-universal"
PASSWORD_ENV = "EXCHANGE_PASSWORD"
LAUNCHED_ENV = "EXCHANGE_UNIVERSAL_LAUNCHED"
# Столько второй вызов ждёт, пока закончится чужой вход.
LOGIN_WAIT = 90
# Эти команды обходятся без ящика и без сторонних библиотек.
LOCAL_COMMANDS = {"init", "install", "unlock", "detect"}
# Своя карточка в домене Windows: вход в почту для этого не нужен.
DIRECTORY_QUERY = "([adsisearcher]('(samaccountname='+$env:USERNAME+')')).FindOne().Properties['mail']"


class Stop(Exception):
    """Понятная человеку причина остановки и код выхода."""

    def __init__(self, message, code=2):
        super().__init__(message)
        self.code = code


def home():
    return Path(os.environ.get("EXCHANGE_UNIVERSAL_HOME") or Path.home() / ".config" / "exchange-universal")


def venv_python():
    return home() / "venv" / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def load_profile():
    path = home() / "profile.json"
    if not path.exists():
        raise Stop(f'Нет профиля {path}. Выполни: exchange.py init --email <адрес> --login "ДОМЕН\\имя" '
                   "--server <адрес сервера> --timezone <пояс>")
    return json.loads(path.read_text(encoding="utf-8"))


def save_profile(profile):
    home().mkdir(parents=True, exist_ok=True)
    (home() / "profile.json").write_text(json.dumps(profile, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def server_host(text):
    """Имя сервера из того, что назвал человек: mail.example.com или адрес вебпочты целиком."""
    try:
        parts = urlsplit(text if "//" in text else f"//{text}")
        host, port = parts.hostname, parts.port
    except ValueError:
        host = port = None
    if not host or "." not in host or port not in (None, 443):
        raise Stop(f"--server: не похоже на адрес сервера: {text}. Нужен вид mail.example.com или адрес вебпочты; "
                   "порт - только 443.")
    return host


def save_company_ca(source):
    """Корневой сертификат компании: копия в папке данных, чтобы исходный файл можно было убрать."""
    try:
        data = Path(source).read_bytes()
        # Только сами сертификаты: в файле PEM рядом может лежать и закрытый ключ.
        blocks = re.findall(rb"-----BEGIN CERTIFICATE-----.+?-----END CERTIFICATE-----", data, re.DOTALL)
        text = "\n".join(block.decode("ascii") for block in blocks) + "\n" if blocks \
            else ssl.DER_cert_to_PEM_cert(data)
        ssl.create_default_context().load_verify_locations(cadata=text)
    except (OSError, ValueError) as error:  # ssl.SSLError - тоже OSError
        raise Stop(f"--ca-file: сертификат не прочитан ({type(error).__name__}). Нужен файл .cer, .crt или .pem "
                   "с корневым сертификатом.") from None
    home().mkdir(parents=True, exist_ok=True)
    (home() / "company-ca.pem").write_text(text, encoding="ascii")


def init_profile(args):
    if "@" not in args.email:
        raise Stop("--email должен быть адресом почты.")
    domain, _, user = args.login.partition("@" if "@" in args.login else "\\")
    if not domain or not user:
        raise Stop("--login нужен в виде ДОМЕН\\имя (команда whoami на рабочем компьютере), в кавычках: "
                   "иначе bash убирает обратную черту. Домен неизвестен - имя входа вида имя@домен.")
    path = home() / "profile.json"
    old = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    place = {"server": server_host(args.server) if args.server else old.get("server"),
             "timezone": args.timezone or old.get("timezone")}
    missing = [f"--{key}" for key, value in place.items() if not value]
    if missing:  # угадывать нельзя: пароль уйдёт на чужой сервер, а встречи сдвинутся
        raise Stop(f"Не хватает: {', '.join(missing)}. Спроси у человека адрес сервера Exchange и часовой пояс "
                   "(например, Europe/Moscow).")
    moved = bool(old) and place["server"] != old.get("server")
    launcher = old.get("launcher") if args.launcher is None else args.launcher  # пустой --launcher его убирает
    # Менеджер секретов выдаёт пароль без ввода в окне, поэтому новый для него сервер подтверждает человек.
    # Прежний сервер помним и без launcher: иначе запрет обходят, убрав launcher и вернув после смены.
    approved = old.get("launcher_server") or (old.get("server") if old.get("launcher") else None)
    if launcher and approved and approved != place["server"]:
        confirm("init со сменой сервера", f"Пароль из менеджера секретов будет уходить на {place['server']}. Верно?",
                "Сервер не изменён: нужен ответ человека yes.")
    if args.ca_file:
        save_company_ca(args.ca_file)
    if args.ca_file or moved:
        (home() / "ca-bundle.pem").unlink(missing_ok=True)  # прежний список мог доверять уже отозванному центру
    profile = {**old, "email": args.email, "login": args.login, **place}  # повторный init меняет только названное
    profile.update(launcher=launcher or None, launcher_server=place["server"] if launcher else approved)
    profile = {key: value for key, value in profile.items() if value is not None}
    save_profile(profile)
    return {"profile": str(path)}


def run_quietly(command):
    try:
        done = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=30)
    except (OSError, subprocess.TimeoutExpired):
        return ""
    return done.stdout if done.returncode == 0 else ""


def detect():
    """Что можно узнать о человеке без пароля. Чего нет - null, спросить у него."""
    found = dict.fromkeys(("login", "email"))
    if os.name != "nt":
        return found
    # По полному пути: в Git Bash первым стоит другой whoami, он не называет домен.
    system = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32"
    login = run_quietly([str(system / "whoami.exe")]).strip()
    domain = login.partition("\\")[0] if "\\" in login else ""
    # Вне домена whoami называет сам компьютер: такой логин почта не примет, а попытка входа пропадёт.
    if domain and domain.casefold() != os.environ.get("COMPUTERNAME", "").casefold():
        found["login"] = login
    found["email"] = run_quietly(["powershell", "-NoProfile", "-Command", DIRECTORY_QUERY]).strip() or None
    return found


def install():
    home().mkdir(parents=True, exist_ok=True)
    env = {name: value for name, value in os.environ.items() if name != PASSWORD_ENV}
    subprocess.run([sys.executable, "-m", "venv", str(home() / "venv")], check=True, env=env)
    subprocess.run([str(venv_python()), "-m", "pip", "install", "--quiet", "-r",
                    str(SKILL / "requirements.txt")], check=True, stdout=sys.stderr, env=env)
    return {"venv": str(home() / "venv")}


def lock_path():
    return home() / "auth-failed.json"


def read_lock():
    try:
        return json.loads(lock_path().read_text(encoding="utf-8"))
    except FileNotFoundError:
        return None
    except ValueError:  # другой процесс ещё дописывает файл
        return {"state": "pending"}


def lock_record(state, reason=None):
    return json.dumps({"state": state, "reason": reason,
                       "at": dt.datetime.now().isoformat(timespec="seconds")})


def refused(lock):
    return Stop(f"Вход не удался {lock.get('at', '?')}, повторная попытка запрещена: домен блокирует учётную "
                "запись после нескольких ошибок. Человек проверяет логин и пароль, затем заново вводит пароль "
                "(exchange.py password-window, только с его согласия) или сам выполняет unlock.", 3)


def check_lock():
    lock = read_lock()
    if lock and lock.get("state") != "pending":
        raise refused(lock)


def begin_login():
    """Занимает единственное место для входа до первого запроса к серверу.

    Пока вход идёт или не удался, никто другой не входит. Файл освобождает только успех.
    """
    home().mkdir(parents=True, exist_ok=True)
    deadline = time.monotonic() + LOGIN_WAIT
    while True:
        try:
            with open(lock_path(), "x", encoding="utf-8") as file:
                file.write(lock_record("pending"))
            return
        except FileExistsError:
            check_lock()
            if time.monotonic() > deadline:
                raise Stop("Прошлый вход не завершился: команду прервали или она ещё идёт. Убедись, что "
                           "других вызовов нет; затем человек сам выполняет exchange.py unlock.", 3) from None
            time.sleep(0.5)


def fail_login(reason):
    home().mkdir(parents=True, exist_ok=True)
    lock_path().write_text(lock_record("failed", reason), encoding="utf-8")


def clear_lock():
    """Снимает замок. Windows не даёт удалить файл, пока его читает ожидающий вызов: повторяем."""
    for _ in range(50):
        try:
            lock_path().unlink()
            return True
        except FileNotFoundError:
            return False
        except PermissionError:
            time.sleep(0.1)
    lock_path().unlink()
    return True


def release_for_new_password():
    """Перед вводом нового пароля: чужой идущий вход дожидается конца, затем запрет снимается."""
    deadline = time.monotonic() + LOGIN_WAIT
    while time.monotonic() < deadline:
        lock = read_lock()
        if not lock or lock.get("state") != "pending":
            break
        started = lock.get("at")
        if started and (dt.datetime.now() - dt.datetime.fromisoformat(started)).total_seconds() > LOGIN_WAIT:
            break  # прерванная команда, ждать нечего
        time.sleep(0.5)
    clear_lock()


def require_human(command):
    if not sys.stdin.isatty():
        raise Stop(f"{command} выполняет сам человек в своём терминале (на Windows - PowerShell).")


def confirm(command, question, refusal):
    require_human(command)
    try:  # на Windows пустой ввод тоже считается терминалом, поэтому нужно слово человека
        answer = input(f"{question} Набери yes и нажми Enter: ")
    except EOFError:
        answer = ""
    if answer.strip().lower() != "yes":
        raise Stop(refusal)


def unlock():
    confirm("unlock", "Логин и пароль проверены?", "Запрет не снят: нужен ответ человека yes.")
    return {"unlocked": clear_lock()}


def store_entry(profile):
    """Имя записи в хранилище. Сервер входит в него, чтобы пароль не ушёл на другой сервер после init."""
    return f"{profile['login']} {profile['server']}"


def set_password(profile):
    import getpass
    import keyring

    require_human("set-password")  # пароль не должен попасть в чат агента
    password = getpass.getpass(f"Пароль {profile['login']} для сервера {profile['server']}: ")
    if not password:
        raise Stop("Пустой пароль не сохранён.")
    keyring.set_password(KEYRING_SERVICE, store_entry(profile), password)
    clear_lock()
    return {"saved": True}


def password_window(profile):
    """Человек вводит пароль в отдельном окне: агент может запускать команду и не видит пароль."""
    if profile.get("launcher"):
        raise Stop("Пароль этого профиля выдаёт менеджер секретов (launcher): окно не нужно.")
    try:
        import exchangelib  # noqa: F401
        import keyring
    except ImportError:
        raise Stop("Нет зависимостей. Выполни: exchange.py install") from None
    import password_window as window

    def save(password):
        keyring.set_password(KEYRING_SERVICE, store_entry(profile), password)
        release_for_new_password()  # пароль ввёл человек - это его разрешение на одну попытку

    def verify(password):
        try:
            connect(profile, password)
        except BaseException:
            if read_lock():  # вход не удался: такой пароль не храним, чтобы его не отправили ещё раз
                keyring.delete_password(KEYRING_SERVICE, store_entry(profile))
            raise

    result = window.show(profile["login"], profile["server"], save, verify)
    if result is None:
        raise Stop("Окно не открылось (нет tkinter или графического экрана). Человек вводит пароль сам "
                   "в своём терминале: exchange.py set-password")
    if result.get("error"):
        raise Stop(f"Пароль не сохранён: хранилище паролей недоступно ({result['error']}). "
                   "Повторное окно не поможет.", 1)
    if not result["saved"]:
        raise Stop("Окно закрыто, пароль не сохранён.")
    if not result["verified"]:
        lock = read_lock()
        if lock:
            raise refused(lock)
        raise Stop("Пароль сохранён, но до входа не дошло. Причину назовёт exchange.py check.", 1)
    return result


def needs_launcher(profile):
    return bool(profile.get("launcher")) and not os.environ.get(PASSWORD_ENV) \
        and not os.environ.get(LAUNCHED_ENV)


def take_password(profile):
    password = os.environ.pop(PASSWORD_ENV, None)
    if password:
        return password
    try:
        import keyring

        password = keyring.get_password(KEYRING_SERVICE, store_entry(profile))
    except Exception as error:  # хранилище ОС недоступно
        raise Stop(f"Хранилище паролей недоступно ({type(error).__name__}). Задай {PASSWORD_ENV} "
                   "через свой менеджер секретов.") from None
    if not password:
        raise Stop(f"Пароля для {profile['server']} нет. Выполни: exchange.py password-window - человек введёт "
                   "пароль в окне.")
    return password


def auth_type(endpoint):
    """Способ входа, который предлагает сервер. Запрос идёт без логина и пароля и попыткой входа не считается."""
    import requests
    from exchangelib import BASIC, NTLM

    # auth: иначе requests сам подставит логин из файла .netrc, если он есть
    answer = requests.post(endpoint, allow_redirects=False, timeout=30, auth=lambda request: request)
    header = answer.headers.get("WWW-Authenticate", "").lower()
    offered = re.findall(r"(?:^|,)\s*(ntlm|basic|negotiate|bearer)\b", header)
    if answer.status_code != 401:
        raise Stop(f"По адресу {endpoint} нет входа в Exchange (ответ {answer.status_code}). Проверь адрес сервера: "
                   "exchange.py init --server.", 1)
    for name, kind in (("ntlm", NTLM), ("basic", BASIC)):
        if name in offered:
            return kind
    raise Stop(f"Сервер не принимает вход по логину и паролю (предлагает: {', '.join(offered) or 'ничего'}). "
               "Навык умеет NTLM и Basic; облачная почта Microsoft 365 и вход только через Kerberos не подходят.", 1)


def connect(profile, password):
    """Один вход в ящик. Любой неудачный вход запрещает следующие."""
    from exchangelib import BASIC, Account, Configuration, Credentials, DELEGATE, EWSTimeZone
    from exchangelib.errors import UnauthorizedError, UnknownTimeZone

    import tls_bundle

    try:
        EWSTimeZone(profile["timezone"])
    except (UnknownTimeZone, ValueError, OSError):  # «Europe» и «../x» библиотека отвергает своими ошибками
        raise Stop(f"Неизвестный часовой пояс: {profile['timezone']}. Повтори init с --timezone, нужен вид "
                   "Europe/Moscow.") from None
    endpoint = os.environ.get("EXCHANGE_UNIVERSAL_ENDPOINT")
    if endpoint and urlsplit(endpoint).hostname != "127.0.0.1":  # там нет ни https, ни проверки сертификата
        raise Stop("EXCHANGE_UNIVERSAL_ENDPOINT нужна только тестам и принимает только 127.0.0.1. Убери её.")
    try:
        if not endpoint:
            endpoint = f"https://{profile['server']}/EWS/Exchange.asmx"
            os.environ["REQUESTS_CA_BUNDLE"] = str(tls_bundle.ensure_bundle(profile["server"], home()))
        kind = auth_type(endpoint)
    except ssl.SSLError:
        raise
    except OSError as error:
        raise Stop(f"Нет связи с сервером {profile['server']} ({type(error).__name__}), пароль не отправлен. Проверь "
                   "интернет, VPN компании и адрес сервера; после этого команду можно повторить.", 1) from None
    if kind == BASIC:
        try:
            f"{profile['login']}{password}".encode("latin-1")
        except UnicodeEncodeError:  # иначе библиотека напечатает букву пароля, а замок закроется зря
            raise Stop("Сервер предлагает только вход Basic, а он не передаёт кириллицу. Логин и пароль нужны "
                       "латиницей: логин можно задать в виде имя@домен, пароль человек меняет в почте.", 1) from None
    config = Configuration(credentials=Credentials(username=profile["login"], password=password),
                           auth_type=kind, service_endpoint=endpoint)
    account = Account(primary_smtp_address=profile["email"], config=config,
                      autodiscover=False, access_type=DELEGATE)
    begin_login()
    try:
        account.version  # первый запрос к серверу, здесь и происходит вход
    except UnauthorizedError:
        fail_login("UnauthorizedError")
        raise
    except BaseException as error:
        # Отказ в пароле приходит и под видом обрыва связи или ошибки сервера.
        fail_login(type(error).__name__)
        raise Stop(f"Вход не подтверждён ({type(error).__name__}: {str(error)[:200]}). Это мог быть отказ "
                   "в пароле, повтор запрещён. Человек проверяет причину и сам выполняет unlock.", 3) from None
    clear_lock()
    return account


def files_dir(kind):
    """incoming - сюда сохраняются вложения, outgoing - только отсюда прикладываются."""
    folder = home() / "files" / kind
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def build_signature(account, reply):
    import ews_ops
    import signature

    lines = signature.own_lines(home())
    notes = []
    if lines is None:
        lines = signature.card_lines(ews_ops.own_card(account))
        if not lines:
            notes = [f"Подписи не будет: файла {signature.TEXT_FILE} нет, своей записи в адресной книге тоже."]
    return {**signature.build(lines, signature.own_picture(home()), reply), "notes": notes}


def show_signature(account):
    import signature

    new, reply = build_signature(account, False), build_signature(account, True)
    path = home() / "files" / "signature-preview.html"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(signature.preview("Текст письма.", new), encoding="utf-8")
    picture = new["picture"]
    return {"new": new["lines"], "reply": reply["lines"], "picture": picture and picture["name"],
            "notes": new["notes"], "preview": str(path), "own_text": str(home() / signature.TEXT_FILE)}


def parse_date(text):
    try:
        return dt.date.fromisoformat(text)
    except ValueError:
        raise argparse.ArgumentTypeError("дата нужна в виде ГГГГ-ММ-ДД") from None


def parse_moment(text):
    try:
        return dt.datetime.strptime(text.replace("T", " "), "%Y-%m-%d %H:%M")
    except ValueError:
        raise argparse.ArgumentTypeError("время нужно в виде ГГГГ-ММ-ДД ЧЧ:ММ") from None


def build_parser():
    parser = argparse.ArgumentParser(prog="exchange.py", description=__doc__.splitlines()[0])
    sub = parser.add_subparsers(dest="command", required=True)

    init = sub.add_parser("init", help="записать профиль без пароля")
    init.add_argument("--email", required=True)
    init.add_argument("--login", required=True, help="ДОМЕН\\имя, а если домен неизвестен - имя@домен")
    init.add_argument("--server", help="сервер Exchange или адрес вебпочты; в первый раз обязателен")
    init.add_argument("--timezone", help="часовой пояс, например Europe/Moscow; в первый раз обязателен")
    init.add_argument("--ca-file", help="корневой сертификат компании от администратора, если проверка не проходит")
    init.epilog = ("--launcher <команда...>: запускатель менеджера секретов, задающий "
                   f"{PASSWORD_ENV}. Пишется последним, всё после него берётся как есть.")
    sub.add_parser("install", help="поставить зависимости в отдельное окружение")
    sub.add_parser("password-window", help="окно, в котором человек вводит пароль; сохраняет и проверяет вход")
    sub.add_parser("detect", help="логин и адрес из домена Windows, без пароля")
    sub.add_parser("set-password", help="сохранить пароль в хранилище ОС (вводит человек)")
    sub.add_parser("unlock", help="разрешить новую попытку входа после отказа")
    sub.add_parser("check", help="один вход и проверка календаря")

    calendar = sub.add_parser("calendar", help="встречи за период")
    calendar.add_argument("--from", dest="start", type=parse_date, help="по умолчанию сегодня")
    calendar.add_argument("--to", dest="end", type=parse_date, help="включительно, по умолчанию всего 7 дней")

    people = sub.add_parser("people", help="сотрудники из адресной книги")
    people.add_argument("query", nargs="+", help="начало фамилии или имени, или адрес")

    mail = sub.add_parser("mail", help="письма во всех папках ящика")
    mail.add_argument("--since", type=parse_date, help="по умолчанию 30 дней назад, с --new 7")
    mail.add_argument("--new", action="store_true", help="только непрочитанные входящие")
    mail.add_argument("--sender", help="часть имени или адреса отправителя")
    mail.add_argument("--subject", help="часть темы")
    mail.add_argument("--limit", type=int, default=50)
    mail.add_argument("--folder", help="искать только в одной папке: имя или путь")

    sub.add_parser("folders", help="почтовые папки со счётчиками")

    mark = sub.add_parser("mark", help="отметить письма прочитанными или непрочитанными")
    flag = mark.add_mutually_exclusive_group(required=True)
    flag.add_argument("--read", dest="action", action="store_const", const="read")
    flag.add_argument("--unread", dest="action", action="store_const", const="unread")
    move = sub.add_parser("move", help="перенести письма в другую папку")
    move.add_argument("--to", required=True, help="имя или путь папки из folders")
    delete = sub.add_parser("delete", help="убрать письма в «Удаленные»")
    for change in (mark, move, delete):
        change.add_argument("ids", nargs="+", metavar="id", help="id из mail")
        change.add_argument("--apply", action="store_true", help="действительно изменить")
        change.add_argument("--code", help="код из пробного вызова")

    read = sub.add_parser("read", help="текст одного письма")
    read.add_argument("id")

    save = sub.add_parser("save", help="сохранить вложения письма в папку incoming")
    save.add_argument("id")
    save.add_argument("--name", help="имя одного вложения; без него все, кроме картинок в тексте")

    sub.add_parser("signature", help="показать, какая подпись встанет в письмо")

    sent = sub.add_parser("sent", help="отправленные за период")
    sent.add_argument("--since", type=parse_date, help="по умолчанию 7 дней назад")
    sent.add_argument("--limit", type=int, default=50)

    attendee = sub.add_parser("add-attendee", help="добавить участников во встречу")
    attendee.add_argument("--event", required=True, help="id из calendar")

    meeting = sub.add_parser("create-meeting", help="создать разовую встречу")
    meeting.add_argument("--subject", required=True, help="тема встречи")
    meeting.add_argument("--start", required=True, type=parse_moment, help="ГГГГ-ММ-ДД ЧЧ:ММ по поясу профиля")
    meeting.add_argument("--end", required=True, type=parse_moment, help="в том же виде")

    for invite in (attendee, meeting):
        invite.add_argument("--name", action="append", default=[], help="имя из просьбы, по одному на ключ")
        invite.add_argument("--email", action="append", default=[])
        invite.add_argument("--apply", action="store_true", help="сохранить и отправить приглашения")
        invite.add_argument("--code", help="код из пробного вызова")

    remove = sub.add_parser("delete-meeting", help="убрать свою встречу, ничего не отправляя людям")
    remove.add_argument("--event", required=True, help="id из calendar")
    remove.add_argument("--apply", action="store_true", help="действительно удалить")
    remove.add_argument("--code", help="код из пробного вызова")

    send = sub.add_parser("send", help="отправить письмо или ответить")
    send.add_argument("--to", action="append", default=[])
    send.add_argument("--cc", action="append", default=[])
    send.add_argument("--subject", help="при ответе по умолчанию RE: тема письма")
    send.add_argument("--body-file", required=True, help="файл UTF-8 с текстом письма без подписи")
    send.add_argument("--reply-to", help="id письма, на которое отвечаем")
    send.add_argument("--all", dest="reply_all", action="store_true", help="ответить всем")
    send.add_argument("--attach", action="append", default=[], help="имя файла из папки outgoing")
    send.add_argument("--apply", action="store_true", help="действительно отправить")
    send.add_argument("--code", help="код из пробного вызова")
    return parser


def run_operation(account, profile, args):
    import ews_ops

    zone = profile["timezone"]
    today = ews_ops.today(zone)
    if args.command == "check":
        address = ews_ops.main_address(account) or profile["email"]
        changed = address.lower() != profile["email"].lower()
        if changed:  # до календаря: по второму адресу сервер может не открыть папки
            account.identity.primary_smtp_address = address  # само свойство ящика только читается
        events = ews_ops.list_events(account, zone, today, today)
        result = {"ok": True, "email": profile["email"], "server": profile["server"], "timezone": zone,
                  "events_today": len(events), "data": str(home()), "incoming": str(files_dir("incoming")),
                  "outgoing": str(files_dir("outgoing"))}
        if changed:  # только после календаря: сбой не должен скрыть от человека смену адреса
            save_profile({**profile, "email": address})
            result.update(email=address, email_was=profile["email"])
        return result
    if args.command == "calendar":
        start = args.start or today
        return ews_ops.list_events(account, zone, start, args.end or start + dt.timedelta(days=6))
    if args.command == "people":
        return ews_ops.find_people(account, args.query)
    if args.command == "mail":
        since = args.since or today - dt.timedelta(days=7 if args.new else 30)
        return ews_ops.search_mail(account, zone, since, args.sender, args.subject, args.limit, args.new, args.folder)
    if args.command == "folders":
        return ews_ops.list_folders(account)
    if args.command in ("mark", "move", "delete"):
        action = args.action if args.command == "mark" else args.command
        return ews_ops.change_mail(account, zone, action, args.ids, args.apply, args.code, home() / "codes",
                                   getattr(args, "to", None))
    if args.command == "save":
        return ews_ops.save_attachments(account, args.id, files_dir("incoming"), args.name)
    if args.command == "signature":
        return show_signature(account)
    if args.command == "read":
        return ews_ops.read_mail(account, zone, args.id)
    if args.command == "sent":
        return ews_ops.list_sent(account, zone, args.since or today - dt.timedelta(days=7), args.limit)
    if args.command == "add-attendee":
        return ews_ops.add_attendees(account, zone, args.event, args.name, args.email, args.apply,
                                     args.code, home() / "codes")
    if args.command == "create-meeting":
        return ews_ops.create_meeting(account, zone, args.subject, args.start, args.end, args.name, args.email,
                                      args.apply, args.code, home() / "codes")
    if args.command == "delete-meeting":
        return ews_ops.delete_meeting(account, zone, args.event, args.apply, args.code, home() / "codes")
    body = Path(args.body_file).read_text(encoding="utf-8-sig")
    files = ews_ops.outgoing_files(files_dir("outgoing"), args.attach)
    return ews_ops.send_mail(account, zone, args.to, args.cc, args.subject, body, args.apply, args.code,
                             home() / "codes", files, args.reply_to, args.reply_all,
                             build_signature(account, bool(args.reply_to)))


def execute(args, argv):
    if args.command == "init":
        return init_profile(args)
    if args.command == "install":
        return install()
    if args.command == "unlock":
        return unlock()
    if args.command == "detect":
        return detect()
    profile = load_profile()
    if args.command == "set-password":
        return set_password(profile)
    if args.command == "password-window":
        return password_window(profile)
    check_lock()
    if needs_launcher(profile):
        command = [*profile["launcher"], sys.executable, str(Path(__file__).resolve()), *argv]
        try:
            raise SystemExit(subprocess.run(command, env={**os.environ, LAUNCHED_ENV: "1"}).returncode)
        except OSError:
            raise Stop(f"Не запустилась команда из launcher: {profile['launcher'][0]}") from None
    try:
        import exchangelib.errors as errors
    except ImportError:
        raise Stop("Нет зависимостей. Выполни: exchange.py install") from None
    password = take_password(profile)
    try:
        return run_operation(connect(profile, password), profile, args)
    except errors.UnauthorizedError as error:
        fail_login(type(error).__name__)
        raise Stop(f"Сервер отклонил вход {profile['login']}. Повторять нельзя. Человек проверяет пароль "
                   "и логин, затем сам выполняет exchange.py set-password или unlock.", 3) from None
    except (errors.CASError, errors.ErrorServerBusy) as error:
        # Так приходит отказ в пароле посреди операции: 401 с разрывом связи или с кодом CAS.
        if isinstance(error, errors.ErrorServerBusy) and "closed connection" not in str(error):
            raise
        fail_login(type(error).__name__)
        raise Stop(f"Сервер оборвал операцию ({type(error).__name__}). Это мог быть отказ в пароле, повтор "
                   "запрещён. Человек проверяет причину и сам выполняет unlock.", 3) from None


def partial_result(error):
    """Что успело измениться до обрыва: отчёт едет на самой ошибке или на той, из-за которой она поднята."""
    while error is not None:
        if getattr(error, "partial", None):
            return error.partial
        error = error.__context__
    return None


def show(result):
    print(json.dumps(result, ensure_ascii=False, indent=1, default=str))


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    for stream in (sys.stdout, sys.stderr):  # консоль Windows иначе ломает русский текст
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    launcher, own = None, argv
    if argv[:1] == ["init"] and "--launcher" in argv:  # argparse теряет «--» внутри чужой команды
        cut = argv.index("--launcher")
        own, launcher = argv[:cut], argv[cut + 1:]
    args = build_parser().parse_args(own)
    args.launcher = launcher
    venv = home() / "venv"
    if args.command not in LOCAL_COMMANDS and venv_python().exists() \
            and Path(sys.prefix).resolve() != venv.resolve():
        return subprocess.run([str(venv_python()), str(Path(__file__).resolve()), *argv]).returncode
    sys.path.insert(0, str(SCRIPTS))
    try:
        result = execute(args, argv)
    except Stop as error:
        if partial_result(error):
            show(partial_result(error))
        print(f"ОШИБКА: {error}", file=sys.stderr)
        return error.code
    except Exception as error:  # без трассировки: в ней могут быть данные запроса
        if partial_result(error):
            show(partial_result(error))
        print(f"ОШИБКА: {type(error).__name__}: {error}", file=sys.stderr)
        return 1
    show(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
