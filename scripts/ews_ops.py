"""Операции с ящиком. Получают готовый account, поэтому проверяются без сервера."""

import datetime as dt
import hashlib
import json
import re
import secrets
import time
import unicodedata
from collections import Counter
from difflib import SequenceMatcher
from itertools import permutations
from pathlib import Path

from exchangelib import Attendee, CalendarItem, EWSDateTime, EWSTimeZone, FileAttachment, HTMLBody, Mailbox, Message
from exchangelib.items import (SEND_TO_ALL_AND_SAVE_COPY, SEND_TO_CHANGED_AND_SAVE_COPY, SEND_TO_NONE,
                               MeetingCancellation, MeetingMessage, MeetingRequest, MeetingResponse,
                               PostItem)
from exchangelib.version import EXCHANGE_2013

import signature as signatures

# Сколько живёт неиспользованный код пробного показа.
CODE_LIFETIME = 7 * 24 * 3600
# Больше стольких совпадений адресная книга за один запрос не отдаёт.
DIRECTORY_LIMIT = 100
SHOWN_CANDIDATES = 15
# Насколько слово из просьбы должно совпасть со словом имени, чтобы счесть это опечаткой.
TYPO_RATIO = 0.75
WEEKDAYS = ("пн", "вт", "ср", "чт", "пт", "сб", "вс")
SUBJECT_LIMIT = 255
# Как у встречи, созданной в Outlook: без этих полей напоминания не будет ни у кого.
REMINDER_MINUTES = 15
# Свои папки спама, заведённые правилами ящика рядом с системной.
SPAM_NAMES = {"спам", "spam"}
WINDOWS_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"{p}{n}" for p in ("COM", "LPT") for n in range(1, 10))}


class Refused(Exception):
    """Операция отклонена до изменения данных."""


def _start_of(zone, day):
    return EWSDateTime(day.year, day.month, day.day, tzinfo=EWSTimeZone(zone))


def today(zone):
    """Сегодня у человека: часы компьютера, где работает агент, могут идти по другому поясу."""
    return dt.datetime.now(EWSTimeZone(zone)).date()


def _time(zone, value):
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        return value.astimezone(EWSTimeZone(zone)).strftime("%Y-%m-%d %H:%M")
    return value.isoformat()  # встреча на весь день


def _address(mailbox):
    return ((mailbox.email_address if mailbox else "") or "").lower()


def _person(mailbox):
    if mailbox is None:
        return None
    return {"name": mailbox.name, "email": mailbox.email_address}


# --- Код показа: с --apply проходит только тот состав, который человек видел ---

def _digest(composition):
    text = json.dumps(composition, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _issue_code(folder, composition):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    digest = _digest(composition)
    for old in folder.iterdir():  # у одного состава действует только последний код, иначе отправят дважды
        try:
            if time.time() - old.stat().st_mtime > CODE_LIFETIME or old.read_text(encoding="utf-8") == digest:
                old.unlink(missing_ok=True)
        except FileNotFoundError:
            continue
    code = secrets.token_hex(3)
    (folder / code).write_text(digest, encoding="utf-8")
    return code


def _redeem_code(folder, code, composition):
    """Гасит код до изменения на сервере: повтор не проходит даже после обрыва связи."""
    again = Refused("Нет такого кода показа: --apply проходит только с --code из пробного вызова, и один раз. "
                    "Если действие уже запускали, сначала проверь, что получилось: sent, calendar или mail.")
    if not re.fullmatch(r"[0-9a-f]{6}", code or ""):
        raise again
    path = Path(folder) / code
    try:
        stored = path.read_text(encoding="utf-8")
        expired = time.time() - path.stat().st_mtime > CODE_LIFETIME
    except FileNotFoundError:
        raise again from None
    if expired:
        raise again
    if stored != _digest(composition):
        raise Refused("После показа что-то изменилось. Сделай пробный вызов заново и покажи человеку.")
    try:
        path.unlink()
    except FileNotFoundError:
        raise again from None


# --- Календарь ---

def _attendees(item):
    # resources - туда Outlook записывает переговорную, забронированную из него
    return [*(item.required_attendees or []), *(item.optional_attendees or []),
            *(getattr(item, "resources", None) or [])]


def _event(account, zone, item):
    return {
        "id": item.id,
        "mine": _address(item.organizer) == account.primary_smtp_address.lower(),
        "subject": item.subject,
        "start": _time(zone, item.start),
        "end": _time(zone, item.end),
        "organizer": _person(item.organizer),
        "location": item.location,
        "recurring": getattr(item, "type", "Single") != "Single",
        "attendees": [{**_person(a.mailbox), "response": a.response_type} for a in _attendees(item)],
    }


def list_events(account, zone, first_day, last_day):
    view = account.calendar.view(start=_start_of(zone, first_day),
                                 end=_start_of(zone, last_day + dt.timedelta(days=1)))
    return [_event(account, zone, item) for item in view]


# --- Адресная книга ---

def _matches(account, query):
    """Пары (ящик, карточка) из адресной книги компании, без личных контактов."""
    from exchangelib.errors import ErrorNameResolutionNoResults

    try:
        matches = account.protocol.resolve_names([query], return_full_contact_data=True,
                                                 search_scope="ActiveDirectory")
    except ErrorNameResolutionNoResults:
        return []
    found = []
    for match in matches:
        if isinstance(match, ErrorNameResolutionNoResults):
            continue
        if isinstance(match, Exception):
            raise match
        found.append(match)
    return found


def _card(mailbox, contact):
    person = _person(mailbox) or {}
    if contact is not None:
        addresses = contact.physical_addresses or []
        person.update(
            name=contact.display_name or person.get("name"),
            job_title=contact.job_title,
            department=contact.department,
            city=next((a.city for a in addresses if a.city), None),
        )
    if (getattr(mailbox, "mailbox_type", None) or "").endswith("DL"):
        person["list"] = "список рассылки"
    return person


def find_people(account, queries):
    found = {}
    for query in queries:
        cards = [_card(*match) for match in _matches(account, query)]
        if not cards and "@" not in query:
            cards = [{**p, "by_spelling": True} for p in _similar(account, query)]
        found[query] = cards
    return found


def own_card(account):
    """Своя запись адресной книги - данные для подписи. None - ящик скрыт из книги."""
    own = account.primary_smtp_address.lower()
    for mailbox, contact in _matches(account, own):
        if _address(mailbox) == own:
            phones = getattr(contact, "phone_numbers", None) or []
            mobile = next((p.phone_number for p in phones if p.label == "MobilePhone"), None)
            return {**_card(mailbox, contact), "mobile": mobile}
    return None


def main_address(account):
    """Основной адрес своего ящика. В профиле может стоять второй, а организатора и получателей сервер
    называет основным: свои встречи казались бы чужими. None - книга не назвала один почтовый ящик."""
    try:
        matches = _matches(account, account.primary_smtp_address)
    except Exception as error:
        _stop_unless_folder_problem(error)  # книга закрыта - работаем с названным адресом; отказ во входе идёт выше
        return None
    if len(matches) != 1 or matches[0][0].mailbox_type != "Mailbox":  # рассылка, контакт, общая папка
        return None
    address = _address(matches[0][0])
    return address if "@" in address else None


def _words(text):
    return set((text or "").casefold().replace("ё", "е").split())


def _in_department(person, hint):
    """Все слова уточнения - начала слов отдела: «склад» подходит к «Логистика/Склад»."""
    words, parts = (re.findall(r"\w+", " ".join(_words(text))) for text in (person.get("department"), hint))
    return bool(parts) and all(any(word.startswith(part) for word in words) for part in parts)


def _likeness(asked, name, surname=None):
    """Сходство имени с просьбой или None. Каждому слову просьбы нужно своё похожее слово имени:
    иначе одно «Петров» отвечает и за фамилию «Петров», и за имя «Пётр».
    Исключение: фамилия названа точно, а имя другое - имена путают."""
    words = re.findall(r"\w+", " ".join(_words(name)))
    rows = ([SequenceMatcher(None, part, word).ratio() for part, word in zip(asked, row)]
            for row in permutations(words, len(asked)))
    best = max((sum(row) for row in rows if min(row) >= TYPO_RATIO), default=None)
    # Порядок слов в имени у компаний разный. Поле фамилии пустое - считаем фамилией последнее слово.
    family = re.findall(r"\w+", surname.casefold().replace("ё", "е")) if surname \
        else re.findall(r"\w+", (name or "").casefold().replace("ё", "е"))[-1:]
    if best is None and set(family) & set(asked):
        return 0  # однофамилец - после похожих по всем словам
    return best


def _similar(account, name):
    """Имя не нашлось - возможна опечатка: берём всех на первые буквы его слов и сравниваем написание.

    Книга ищет только по началу слова, поэтому одна неверная буква иначе даёт пустой ответ.
    """
    asked = re.findall(r"\w+", " ".join(_words(name)))
    people = {}
    for letter in sorted({word[0] for word in asked}):
        for mailbox, contact in _matches(account, letter):
            person = _card(mailbox, contact)
            if person.get("email"):
                people[person["email"].lower()] = (person, getattr(contact, "surname", None))
    scored = [(_likeness(asked, person.get("name"), surname), person) for person, surname in people.values()]
    close = [(score, person) for score, person in scored if score is not None]
    return [person for _, person in sorted(close, key=lambda row: (-row[0], row[1].get("name") or ""))]


def sort_attendees(account, names, emails, present):
    """Каждое имя и адрес попадает ровно в один список: добавлю, уже приглашён, уточни, не нашёл."""
    lists = {"will_add": [], "already_invited": [], "ask": [], "not_found": []}

    def take(query, person):
        address = person["email"].lower()
        key = "already_invited" if address in present else "will_add"
        twin = next((p["query"] for k in ("will_add", "already_invited") for p in lists[k]
                     if p["email"].lower() == address), None)
        lists[key].append({"query": query, **person, **({"same_person_as": twin} if twin else {})})

    for email in emails:
        found = [p for p in (_card(*m) for m in _matches(account, email)) if p.get("email")]
        card = next((p for p in found if p["email"].lower() == email.lower()), None)
        if card:
            take(email, card)
        elif len(found) != 1:
            take(email, {"name": None, "email": email, "external": "не из адресной книги"})
        elif found[0]["email"].lower() in present:  # назван второй адрес того, кто уже приглашён
            take(email, {**found[0], "given": email})
        else:
            lists["ask"].append({"query": email, "candidates": [{**found[0], "given": email}],
                                 "total": 1, "truncated": False})
    for asked in names:  # «Иван (ИТ)» - имя и отдел, названный в просьбе
        name, hint = re.fullmatch(r"\s*(.*?)\s*(?:\((.*)\))?\s*", asked, re.DOTALL).groups()
        matches = _matches(account, name)
        people = [p for p in (_card(*m) for m in matches) if p.get("email")]
        truncated = len(matches) >= DIRECTORY_LIMIT
        if not people:
            close = _similar(account, name)
            if close:  # похожий - не значит тот: только вопрос, даже если он один
                lists["ask"].append({
                    "query": asked,
                    "candidates": [{**p, "invited": True} if p["email"].lower() in present else p
                                   for p in close[:SHOWN_CANDIDATES]],
                    "total": len(close),
                    "truncated": False,
                    "by_spelling": True,
                })
            else:
                lists["not_found"].append(asked)
            continue
        exact = [p for p in people if _words(name) <= _words(p["name"])]
        fits = [p for p in exact if _in_department(p, hint)] if hint else exact
        best = fits[0] if len(fits) == 1 and not truncated else None  # совпадение по части имени - вопрос
        if best and not best.get("list"):
            similar = [p["name"] for p in people if p is not best]
            chosen = {**best, "similar": similar[:SHOWN_CANDIDATES]} if similar else {**best}
            if hint:
                chosen["chosen_by"] = f"отдел из просьбы: {hint}"
            take(asked, chosen)
            continue
        ordered = fits + [p for p in exact if p not in fits] + [p for p in people if p not in exact]
        lists["ask"].append({
            "query": asked,
            "candidates": [{**p, "invited": True} if p["email"].lower() in present else p
                           for p in ordered[:SHOWN_CANDIDATES]],
            "total": len(people),
            "truncated": truncated,
        })
    return lists


# --- Почта ---

def _is_mail_folder(folder):
    kind = getattr(folder, "folder_class", None)
    return kind is None or kind.startswith("IPF.Note")


def _stop_unless_folder_problem(error):
    """Пропустить можно только ошибку самой папки. Отказ во входе и обрыв связи останавливают поиск:
    иначе каждая следующая папка станет новой неудачной попыткой входа."""
    from exchangelib.errors import (ErrorInternalServerTransientError, ErrorServerBusy, ErrorTimeoutExpired,
                                    ResponseMessageError)

    connection = (ErrorInternalServerTransientError, ErrorServerBusy, ErrorTimeoutExpired)
    if not isinstance(error, ResponseMessageError) or isinstance(error, connection):
        raise error


def _summary(zone, folder_name, message):
    return {
        "id": message.id,
        "folder": folder_name,
        "received": _time(zone, message.datetime_received),
        "from": _person(getattr(message, "sender", None)),
        "subject": message.subject,
        "unread": getattr(message, "is_read", None) is False,
    }


def _mail_folders(account):
    """Почтовые папки ящика: id -> (путь от корня ящика, папка)."""
    root = account.msg_folder_root
    folders = [f for f in root.walk() if f.id != root.id]
    names = {f.id: f.name or "" for f in folders}
    parents = {f.id: getattr(getattr(f, "parent_folder_id", None), "id", None) for f in folders}

    def path(fid):
        parts = []
        while fid in names:
            parts.append(names[fid])
            fid = parents[fid]
        return "/".join(reversed(parts))

    return {f.id: (path(f.id), f) for f in folders if _is_mail_folder(f)}


def _find_folder(folders, asked):
    """Папка по имени или пути. Одно имя у двух папок - выбирает человек: путь «Входящие/Счета» или «/Счета»."""
    wanted = asked.strip().casefold()
    by_path = "/" in wanted
    wanted = wanted.strip("/")
    hits = [(path, f) for path, f in folders.values()
            if (path if by_path else f.name or "").casefold() == wanted]
    if not hits:
        raise Refused(f"Нет почтовой папки «{asked}». Список папок - командой folders.")
    if len(hits) > 1:
        paths = ", ".join(sorted(path if "/" in path else f"/{path}" for path, _ in hits))
        raise Refused(f"Папок с именем «{asked}» несколько: {paths}. Назови путь целиком.")
    return hits[0]


def list_folders(account):
    rows = [{"path": path, "total": f.total_count, "unread": f.unread_count}
            for path, f in _mail_folders(account).values()]
    return sorted(rows, key=lambda row: row["path"].casefold())


def _not_incoming(account):
    """id папок, письма из которых не считаются входящими."""
    from exchangelib.errors import ErrorFolderNotFound

    ids = set()
    for name in ("sent", "trash", "drafts", "junk", "outbox"):
        try:
            ids.add(getattr(account, name).id)
        except ErrorFolderNotFound:
            pass
    return ids


def search_mail(account, zone, since, sender, subject, limit, new_only=False, only_folder=None):
    """Ищет во всех почтовых папках: правила ящика раскладывают письма не только во «Входящие»."""
    wanted_sender, wanted_subject = (sender or "").lower(), (subject or "").lower()
    searched, failed, found = 0, [], {}
    skipped = _not_incoming(account) if new_only else set()
    criteria = {"datetime_received__gte": _start_of(zone, since)}
    if new_only:
        criteria["is_read"] = False
    folders = [_find_folder(_mail_folders(account), only_folder)[1]] if only_folder \
        else account.msg_folder_root.walk()
    for folder in folders:
        if new_only and not only_folder:  # вложенные папки идут после родителя и пропускаются вместе с ним
            parent = getattr(folder, "parent_folder_id", None)
            if folder.id in skipped or (folder.name or "").casefold() in SPAM_NAMES \
                    or (parent is not None and parent.id in skipped):
                skipped.add(folder.id)
                continue
        if not _is_mail_folder(folder):
            continue
        searched += 1
        if getattr(folder, "total_count", None) == 0:
            continue
        try:
            items = list(folder.filter(**criteria).only("subject", "sender", "datetime_received", "message_id", "is_read"))
        except Exception as error:  # папку называем в ответе, а не пропускаем молча
            _stop_unless_folder_problem(error)
            failed.append({"folder": folder.name, "error": type(error).__name__})
            continue
        for item in items:
            if isinstance(item, Exception):
                _stop_unless_folder_problem(item)
                failed.append({"folder": folder.name, "error": type(item).__name__})
                continue
            who = getattr(item, "sender", None)
            who_text = f"{(who.name if who else '') or ''} {_address(who)}".lower()
            if wanted_sender and wanted_sender not in who_text:
                continue
            if wanted_subject and wanted_subject not in (item.subject or "").lower():
                continue
            key = getattr(item, "message_id", None) or item.id
            found.setdefault(key, []).append((getattr(folder, "id", None), item.datetime_received,
                                              _summary(zone, folder.name, item)))
    # Одно письмо может лежать в нескольких папках: первой называем «живую» копию, остальные - в copies.
    aside = _not_incoming(account) if any(len(copies) > 1 for copies in found.values()) else set()
    rows = []
    for copies in found.values():
        (_, received, message), *others = sorted(copies, key=lambda copy: copy[0] in aside)
        if others:
            message["copies"] = [{key: other[key] for key in ("id", "folder", "unread")} for _, _, other in others]
        rows.append((received, message))
    rows.sort(key=lambda pair: pair[0], reverse=True)
    result = {
        "since": since.isoformat(),
        "folders_searched": searched,
        "folders_failed": failed,
        "matched": len(rows),
        "messages": [message for _, message in rows[:limit]],
    }
    if new_only:  # новых бывают сотни: по разбивке видно, где люди, а где рассылки
        result["by_folder"] = dict(Counter(message["folder"] for _, message in rows).most_common())
    return result


def _fetch_one(account, item_id):
    items = list(account.fetch(ids=[(item_id, None)]))
    if not items or isinstance(items[0], Exception):
        raise Refused("Объект с таким id не найден. Возьми свежий id из calendar или mail.")
    return items[0]


def _foreign(text):
    """Обрамляет чужой текст случайной меткой, чтобы письмо не могло само «закрыть» свой блок."""
    mark = secrets.token_hex(4)
    return f"[чужой текст {mark}: начало]\n{text}\n[чужой текст {mark}: конец]"


def read_mail(account, zone, item_id):
    item = _fetch_one(account, item_id)
    return {
        "subject": item.subject,
        "from": _person(getattr(item, "sender", None)),
        "to": [_person(m) for m in getattr(item, "to_recipients", None) or []],
        "cc": [_person(m) for m in getattr(item, "cc_recipients", None) or []],
        "received": _time(zone, item.datetime_received),
        "unread": getattr(item, "is_read", None) is False,
        "attachments": [{"name": a.name, "size": getattr(a, "size", None),
                         **({"inline": True} if getattr(a, "is_inline", False) else {})}
                        for a in item.attachments or []],
        "text": _foreign((item.text_body or "").strip()),
    }


def _cut(name, limit=200):
    """Укорачивает по байтам: файловая система считает не буквы. Расширение сохраняется."""
    suffix = Path(name).suffix[-20:]
    stem = name[:len(name) - len(suffix)]
    while stem and len(f"{stem}{suffix}".encode("utf-8")) > limit:
        stem = stem[:-1]
    return f"{stem}{suffix}"


def _safe_name(name):
    name = "".join(c for c in (name or "") if unicodedata.category(c) != "Cf")  # без подмены направления текста
    name = name.replace("\\", "/").split("/")[-1]
    name = _cut(re.sub(r'[<>:"|?*\x00-\x1f]', "_", name).strip(" ."))
    if name.split(".")[0].upper() in WINDOWS_RESERVED:
        name = f"_{name}"
    return name or "файл"


def _write_new(folder, name, content):
    """Пишет файл, не затирая имеющийся: «отчёт.xlsx», «отчёт (2).xlsx»."""
    stem, suffix = Path(name).stem, Path(name).suffix
    number = 1
    while True:
        path = folder / (name if number == 1 else f"{stem} ({number}){suffix}")
        try:
            with open(path, "xb") as file:
                file.write(content)
            return path
        except FileExistsError:
            number += 1


def save_attachments(account, item_id, folder, name=None):
    item = _fetch_one(account, item_id)
    files = [a for a in item.attachments or [] if isinstance(a, FileAttachment)]
    skipped = [] if name else [a.name for a in files if a.is_inline]
    files = [a for a in files if (a.name == name if name else not a.is_inline)]
    if not files:
        raise Refused("Подходящих вложений-файлов нет: смотри список в read. Вложенные письма не сохраняются."
                      + (f" Файлы внутри текста сохраняются по --name: {', '.join(skipped)}" if skipped else ""))
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    saved = []
    for attachment in files:
        content = attachment.content
        path = _write_new(folder, _safe_name(attachment.name), content)
        saved.append({"name": attachment.name, "path": str(path), "size": len(content)})
    return {"saved": saved, **({"skipped_inline": skipped} if skipped else {})}


def list_sent(account, zone, since, limit):
    items = account.sent.filter(datetime_sent__gte=_start_of(zone, since)).order_by("-datetime_sent")
    result = []
    for item in items[:limit]:
        result.append({
            "id": item.id,
            "sent": _time(zone, item.datetime_sent),
            "kind": item.item_class,
            "subject": item.subject,
            "to": [_person(m) for m in getattr(item, "to_recipients", None) or []],
        })
    return result


# --- Изменения: сначала пробный вызов, потом --apply с его кодом ---

def _check_addresses(addresses):
    for address in addresses:
        local, _, domain = address.partition("@")
        if not local or "." not in domain or any(c in address for c in " ,;<>"):
            raise Refused(f"Не адрес почты: {address!r}. Найди адрес командой people.")


def add_attendees(account, zone, event_id, names, emails, apply, code, codes):
    _check_addresses(emails)
    if not names and not emails:
        raise Refused("Некого добавлять: укажи --name или --email.")
    item = _fetch_one(account, event_id)
    if not hasattr(item, "required_attendees"):
        raise Refused("Это не встреча.")
    if _address(item.organizer) != account.primary_smtp_address.lower():
        raise Refused("Организатор встречи не ты: участников меняет только организатор.")
    present = {_address(a.mailbox) for a in _attendees(item)} | {_address(item.organizer)}
    lists = sort_attendees(account, names, emails, present)
    new = list(dict.fromkeys(p["email"].lower() for p in lists["will_add"]))
    result = {"event": _event(account, zone, item), **lists, "applied": False}
    composition = {"mailbox": account.primary_smtp_address, "event": event_id, "subject": item.subject,
                   "start": item.start, "end": item.end, "location": item.location, "present": sorted(present),
                   "add": sorted(new)}
    if not apply:
        if new:
            result["code"] = _issue_code(codes, composition)
        return result
    if not new:
        return result
    _redeem_code(codes, code, composition)
    item.required_attendees = list(item.required_attendees or []) + [
        Attendee(mailbox=Mailbox(email_address=e), response_type="Unknown") for e in new
    ]
    item.save(update_fields=["required_attendees"], send_meeting_invitations=SEND_TO_CHANGED_AND_SAVE_COPY)
    saved = _fetch_one(account, event_id)
    after = {_address(a.mailbox) for a in _attendees(saved)}
    result.update(applied=True, event=_event(account, zone, saved), confirmed=[e for e in new if e in after],
                  missing=[e for e in new if e not in after])
    return result


def create_meeting(account, zone, subject, start, end, names, emails, apply, code, codes):
    """Новая разовая встреча в своём календаре; приглашения уходят только названным людям."""
    _check_addresses(emails)
    subject = subject.strip()
    local = EWSTimeZone(zone)
    start, end = (EWSDateTime(t.year, t.month, t.day, t.hour, t.minute, tzinfo=local) for t in (start, end))
    if not subject:
        raise Refused("Нужна тема встречи: --subject.")
    if len(subject) > SUBJECT_LIMIT:  # библиотека откажет только при сохранении, уже после «да»
        raise Refused(f"Тема длиннее {SUBJECT_LIMIT} знаков: сократи.")
    if end <= start:
        raise Refused("Конец встречи не позже начала.")
    if start <= EWSDateTime.now(tz=local):
        raise Refused("Это время уже прошло. Проверь дату.")
    own = account.primary_smtp_address.lower()
    lists = sort_attendees(account, names, emails, {own})
    new = list(dict.fromkeys(p["email"].lower() for p in lists["will_add"]))
    # Просмотр календаря отдаёт и встречи впритык - пересечением они не считаются.
    overlaps = [{"id": e.id, "subject": e.subject, "start": _time(zone, e.start), "end": _time(zone, e.end)}
                for e in account.calendar.view(start=start, end=end)
                if not isinstance(e.start, dt.datetime) or (e.start < end and e.end > start)]
    meeting = {"subject": subject, "weekday": WEEKDAYS[start.weekday()],
               "start": _time(zone, start), "end": _time(zone, end)}
    twin = next((e for e in overlaps if (e["subject"] or "").strip().casefold() == subject.casefold()
                 and (e["start"], e["end"]) == (meeting["start"], meeting["end"])), None)
    if twin:  # обычно это повтор после оборванного создания
        raise Refused(f"Такая встреча уже есть в календаре (id {twin['id']}). Вторую не создаю: людей "
                      "в неё добавляет add-attendee.")
    result = {"meeting": meeting, **lists, "overlaps": overlaps, "applied": False}
    composition = {"mailbox": account.primary_smtp_address, "new_meeting": subject, "start": start, "end": end,
                   "add": sorted(new)}
    if not apply:
        result["code"] = _issue_code(codes, composition)
        return result
    _redeem_code(codes, code, composition)
    item = CalendarItem(
        account=account, folder=account.calendar, subject=subject, start=start, end=end,
        reminder_is_set=True, reminder_minutes_before_start=REMINDER_MINUTES,
        required_attendees=[Attendee(mailbox=Mailbox(email_address=e), response_type="Unknown") for e in new] or None)
    item.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY if new else SEND_TO_NONE)
    saved = _fetch_one(account, item.id)
    after = {_address(a.mailbox) for a in _attendees(saved)}
    result.update(applied=True, event=_event(account, zone, saved), confirmed=[e for e in new if e in after],
                  missing=[e for e in new if e not in after])
    return result


def delete_meeting(account, zone, event_id, apply, code, codes):
    """Кладёт свою разовую встречу в «Удаленные». Участникам ничего не уходит: встреча остаётся у них в
    календарях, а приглашённая переговорная - занятой."""
    item = _fetch_one(account, event_id)
    # у приглашения из почты участники тоже есть, но это письмо: встреча осталась бы в календаре
    if isinstance(item, MAIL_ITEMS) or not hasattr(item, "required_attendees"):
        raise Refused("Это не встреча из календаря: возьми id из calendar.")
    own = account.primary_smtp_address.lower()
    if _address(item.organizer) != own:
        raise Refused("Организатор встречи не ты: удаляются только свои встречи.")
    if getattr(item, "type", "Single") != "Single":
        raise Refused("Это встреча из серии: повторяющиеся навык не удаляет.")
    present = {_address(a.mailbox): _person(a.mailbox) for a in _attendees(item) if _address(a.mailbox) != own}
    result = {"event": _event(account, zone, item), "not_notified": list(present.values()), "applied": False}
    composition = {"mailbox": account.primary_smtp_address, "delete_meeting": event_id, "subject": item.subject,
                   "start": item.start, "end": item.end, "present": sorted(present)}
    if not apply:
        result["code"] = _issue_code(codes, composition)
        return result
    _redeem_code(codes, code, composition)
    try:
        item.move_to_trash(send_meeting_cancellations=SEND_TO_NONE)
    except Exception as error:  # запрос ушёл: встреча могла быть удалена, а ответ потерян
        error.partial = {"deleted": "unknown"}
        raise
    result["applied"] = True
    return result


MAIL_ITEMS = (Message, MeetingMessage, MeetingRequest, MeetingResponse, MeetingCancellation, PostItem)
# Без списка полей сервер отдаёт письмо целиком, вместе с вложениями.
MAIL_FIELDS = ["subject", "sender", "datetime_received", "is_read", "parent_folder_id"]
# Столько писем за команду успевает пройти до ограничения времени у агента и помещается в командную строку.
MAIL_BATCH = 100


def change_mail(account, zone, action, ids, apply, code, codes, to=None):
    """Отмечает письма (read, unread), переносит (move) или кладёт в «Удаленные» (delete).

    Безвозвратного удаления здесь нет: всё убранное лежит в «Удаленных».
    """
    ids = list(dict.fromkeys(ids))
    if len(ids) > MAIL_BATCH:
        raise Refused(f"За раз не больше {MAIL_BATCH} писем: раздели на части.")
    items = list(account.fetch(ids=[(item_id, None) for item_id in ids], only_fields=MAIL_FIELDS))
    errors = [item for item in items if isinstance(item, Exception)]
    for error in errors:
        _stop_unless_folder_problem(error)
    if errors or len(items) != len(ids):
        kinds = ", ".join(sorted({type(error).__name__ for error in errors}))
        raise Refused(f"Не все письма прочитались по id{f' ({kinds})' if kinds else ''}. Возьми свежие id из mail.")
    folders = _mail_folders(account)
    sources = [getattr(getattr(item, "parent_folder_id", None), "id", None) for item in items]
    for item, source in zip(items, sources):
        if not isinstance(item, MAIL_ITEMS) or source not in folders:
            raise Refused(f"«{item.subject}» - не письмо из почтовой папки. Встречи и контакты эти команды не трогают.")
    target = path = None
    if action == "move":
        path, target = _find_folder(folders, to)
        if target.id == account.trash.id:
            action = "delete"
    elif action == "delete":
        path, target = folders[account.trash.id]
    change, unchanged = [], []
    for item, source in zip(items, sources):
        row = _summary(zone, folders[source][0], item)
        same = source == target.id if target else row["unread"] == (action == "unread")
        (unchanged if same else change).append((item, row))
    result = {"action": action, **({"to": path} if target else {}), "messages": [row for _, row in change],
              **({"unchanged": [row for _, row in unchanged]} if unchanged else {}), "applied": False}
    composition = {"mailbox": account.primary_smtp_address, "mail": action, "ids": sorted(ids),
                   "change": sorted(item.id for item, _ in change), "to": target.id if target else None}
    if not apply:
        if change:
            result["code"] = _issue_code(codes, composition)
        return result
    if not change:
        return result
    _redeem_code(codes, code, composition)
    done, failed = [], []
    for number, (item, row) in enumerate(change):
        try:
            if target:
                item.move(target)  # у письма после переноса новый id
            else:
                item.is_read = action == "read"
                item.save(update_fields=["is_read"])
        except Exception as error:  # одно письмо могли забрать из папки, остальные делаем
            try:
                _stop_unless_folder_problem(error)
            except Exception:  # обрыв связи или отказ во входе: дальше не идём, но сделанное называем
                error.partial = {"action": action, "done": done, "failed": failed,
                                 "unknown": [row], "not_tried": [other for _, other in change[number + 1:]]}
                raise
            failed.append({**row, "error": type(error).__name__})
            continue
        done.append({**row, "id": item.id, **({} if target else {"unread": action == "unread"})})
    result.update(applied=True, done=done, failed=failed)
    del result["messages"]
    return result


def outgoing_files(folder, names):
    """Прикладывать можно только файлы, лежащие прямо в папке для отправки."""
    folder = Path(folder).resolve()
    paths = []
    for name in names:
        path = (folder / name).resolve()
        if path.parent != folder or not path.is_file():
            raise Refused(f"Прикладываются только файлы из {folder}. Нет такого файла там: {name}")
        paths.append(path)
    if len({p.name for p in paths}) != len(paths):
        raise Refused("Один файл приложен дважды.")
    return paths


def _without(addresses, excluded):
    return [a for a in dict.fromkeys(a.lower() for a in addresses) if a not in excluded]


def _reply_recipients(account, original, everyone):
    """Кому и копия ответа - так же, как собирает их Outlook."""
    me = account.primary_smtp_address.lower()
    author = getattr(original, "author", None) or getattr(original, "sender", None)
    to = [_address(m) for m in getattr(original, "to_recipients", None) or []]
    cc = [_address(m) for m in getattr(original, "cc_recipients", None) or []]
    if _address(author) != me:  # на своё письмо отвечаем его получателям
        first = [_address(m) for m in getattr(original, "reply_to", None) or [author] if m]
        to = first + (to if everyone else [])
    others = _without(to, {me})
    to = others or _without(to, set())
    return to, _without(cc if everyone else [], {me, *to})


def send_mail(account, zone, to, cc, subject, body, apply, code, codes, files=(), reply_to=None,
              reply_all=False, signature=None):
    if not body.strip():
        raise Refused("Пустой текст письма.")
    _check_addresses([*to, *cc])
    original = None
    if reply_to:
        original = _fetch_one(account, reply_to)
        if not hasattr(original, "create_reply"):
            raise Refused("Ответить можно только на письмо.")
        base_to, base_cc = _reply_recipients(account, original, reply_all)
        to = _without([*base_to, *to], set())
        cc = _without([*base_cc, *cc], set(to))
        _check_addresses([*to, *cc])
        old = original.subject or ""
        subject = subject or (old if old.lower().startswith("re:") else f"RE: {old}")
    if not to or not subject:
        raise Refused("Нужны получатель (--to) и тема (--subject).")

    contents = [(path.name, path.read_bytes()) for path in files]
    picture = signature["picture"] if signature else None
    html = signatures.document(body, signature)
    result = {"from": account.primary_smtp_address, "to": to, "cc": cc, "subject": subject, "body": body,
              "signature": signature["lines"] if signature else [],
              "picture": {"name": picture["name"], "size": len(picture["content"])} if picture else None,
              "attachments": [{"name": n, "size": len(c)} for n, c in contents],
              "notes": signature["notes"] if signature else [], "sent": False}
    if original is not None:
        seen = {_address(m) for m in [getattr(original, "author", None), getattr(original, "sender", None),
                                      *(getattr(original, "to_recipients", None) or []),
                                      *(getattr(original, "cc_recipients", None) or []),
                                      *(getattr(original, "reply_to", None) or [])]}
        result["reply_to"] = {"subject": original.subject, "from": _person(getattr(original, "sender", None)),
                              "received": _time(zone, original.datetime_received), "all": reply_all,
                              "quotes_original": True,  # сервер допишет исходное письмо под текстом
                              "new_recipients": [a for a in [*to, *cc] if a not in seen]}
    composition = {"mailbox": account.primary_smtp_address, "to": to, "cc": cc, "subject": subject, "html": html,
                   "reply_to": reply_to,
                   "picture": hashlib.sha256(picture["content"]).hexdigest() if picture else None,
                   "files": [(n, hashlib.sha256(c).hexdigest()) for n, c in contents]}
    if not apply:
        result["code"] = _issue_code(codes, composition)
        return result
    _redeem_code(codes, code, composition)

    attachments = [FileAttachment(name=n, content=c) for n, c in contents]
    if picture:
        attachments.append(FileAttachment(name=picture["name"], content=picture["content"],
                                          content_id=signatures.PICTURE_ID, is_inline=True))
    recipients = {"to_recipients": [Mailbox(email_address=a) for a in to],
                  "cc_recipients": [Mailbox(email_address=a) for a in cc]}
    if original is not None:
        reply = original.create_reply(subject, HTMLBody(html), **recipients)
        if not attachments:
            reply.send()
        else:  # вложения к ответу прикладываются только через черновик
            saved = reply.save(account.drafts)
            draft = account.drafts.get(id=saved.id, changekey=saved.changekey)
            draft.attach(attachments)
            draft.send()
    else:
        # До Exchange 2013 письмо с файлом уходит через черновик, а send_and_save не оставляет его копии.
        draft_first = bool(attachments) and account.version.build < EXCHANGE_2013
        message = Message(account=account, folder=account.drafts if draft_first else account.sent, subject=subject,
                          body=HTMLBody(html), **recipients)
        if attachments:
            message.attach(attachments)
        if draft_first:
            message.save()
            message.send()
        else:
            message.send_and_save()
    result["sent"] = True
    return result
