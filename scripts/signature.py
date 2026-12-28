"""Подпись письма: свой текст человека, а без него - имя, должность и мобильный из адресной книги.

Свой текст лежит в signature.txt, картинка - в signature.png или signature.jpg папки данных.
Пустой signature.txt - письма без подписи. Картинка ставится только в новое письмо, в ответе её нет.
"""

import base64
import re
import struct
from html import escape
from pathlib import Path

TEXT_FILE = "signature.txt"
PICTURE_ID = "signature-picture"


def own_lines(folder):
    """Строки своей подписи (текст, жирный); None - своего текста нет."""
    path = Path(folder) / TEXT_FILE
    if not path.is_file():
        return None
    return [(line.rstrip(), False) for line in path.read_text(encoding="utf-8-sig").strip().splitlines()]


def card_lines(card):
    """Подпись из своей записи адресной книги."""
    card = card or {}
    return [(card[key], key == "name") for key in ("name", "job_title", "mobile") if card.get(key)]


def own_picture(folder):
    for suffix in ("png", "jpg"):
        path = Path(folder) / f"signature.{suffix}"
        if path.is_file():
            return {"name": path.name, "content": path.read_bytes()}
    return None


def build(lines, picture, reply):
    """Подпись нового письма или ответа."""
    html = "\n".join(f"{f'<b>{escape(text)}</b>' if bold else escape(text)}<br>" for text, bold in lines)
    return {"lines": [text for text, _ in lines], "html": html,
            "picture": picture if lines and not reply else None}


def _image(picture, source):
    size = ""
    if picture["content"].startswith(b"\x89PNG"):  # ширина и высота лежат в заголовке PNG
        width, height = struct.unpack(">II", picture["content"][16:24])
        size = f' width="{width}" height="{height}"'
    return f'<img src="{source}"{size} alt="">'


def document(body, signature):
    """HTML письма: текст человека без изменений и подпись под ним."""
    text = escape(body.rstrip()).replace("\r\n", "\n").replace("\t", "    ").replace("  ", " &nbsp;")
    text = re.sub(r"(?m)^ ", "&nbsp;", text).replace("\n", "<br>\n")  # иначе письмо схлопнет отступы
    tail = ""
    if signature and signature["lines"]:
        tail = f"<br>\n<br>\n{signature['html']}"
        if signature["picture"]:
            tail += "\n" + _image(signature["picture"], f"cid:{PICTURE_ID}")
    return (f'<html><body><div style="font-family:Calibri,sans-serif;font-size:11pt">\n{text}{tail}\n'
            "</div></body></html>")


def preview(body, signature):
    """Тот же HTML с картинкой внутри файла: открывается в браузере без почты."""
    html = document(body, signature)
    picture = signature["picture"]
    if picture:
        kind = "png" if picture["name"].endswith(".png") else "jpeg"
        data = base64.b64encode(picture["content"]).decode()
        html = html.replace(f"cid:{PICTURE_ID}", f"data:image/{kind};base64,{data}")
    return html.replace("<html><body>", '<html><head><meta charset="utf-8"></head><body>')
