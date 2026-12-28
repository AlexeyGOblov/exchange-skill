"""Окно ввода пароля: человек вводит, программа сохраняет и один раз проверяет вход.

Пароль не печатается и не передаётся другим программам. Одно окно - одна попытка входа:
домен блокирует учётную запись после нескольких ошибок.
"""

import os
import threading

# Агент ждёт команду 10 минут. Ввод, проверка входа и показ итога вместе должны уложиться раньше.
IDLE_MS = 6 * 60 * 1000  # окно без ввода
SHOW_OK_MS = 5 * 1000
SHOW_FAILED_MS = 30 * 1000
ARM_MS = 700  # лишний Enter или второй щелчок не закрывают окно с итогом

SAVED_OK = "Готово: пароль сохранён, вход проверен. Окно можно закрыть."
REFUSED = ("Войти не удалось. Возможные причины: опечатка, раскладка, старый пароль, нет связи.\n"
           "Закройте окно и напишите об этом агенту.")


def submit(password, save, verify):
    """Сохраняет пароль и пробует войти. Возвращает итог и текст для окна."""
    try:
        save(password)
    except Exception as error:
        return {"saved": False, "verified": False, "error": type(error).__name__,
                "text": f"Пароль не сохранён: хранилище паролей недоступно ({type(error).__name__})."}
    try:
        verify(password)
    except Exception:  # текст ошибки не показываем: в нём могут быть данные запроса
        return {"saved": True, "verified": False, "text": REFUSED}
    return {"saved": True, "verified": True, "text": SAVED_OK}


def show(login, server, save, verify):
    """Показывает окно и ждёт человека. None - окно не открылось, иначе словарь с итогом."""
    try:
        import tkinter as tk
    except ImportError:
        return None
    if os.name == "nt":  # без этого на крупном масштабе экрана текст размыт
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
    try:
        root = tk.Tk()
    except tk.TclError:  # нет графического экрана
        return None
    result = {"saved": False, "verified": False}
    root.title("Пароль от почты")
    root.resizable(False, False)
    frame = tk.Frame(root, padx=24, pady=20)
    frame.pack()
    tk.Label(frame, text=f"Учётная запись: {login}", anchor="w").pack(fill="x")
    tk.Label(frame, text=f"Сервер: {server}", anchor="w").pack(fill="x")
    tk.Label(frame, text="Пароль уйдёт на этот сервер. Не узнаёте его - закройте окно.", wraplength=420,
             justify="left", anchor="w").pack(fill="x")
    tk.Label(frame, text="Введите пароль от рабочей почты:", anchor="w").pack(fill="x", pady=(12, 4))
    entry = tk.Entry(frame, show="•", width=36)
    entry.pack(fill="x")
    visible = tk.BooleanVar(value=False)
    tk.Checkbutton(frame, text="Показать пароль", variable=visible, anchor="w",
                   command=lambda: entry.config(show="" if visible.get() else "•")).pack(fill="x")
    status = tk.Label(frame, text="Пароль сохранится в хранилище паролей этого компьютера.",
                      wraplength=420, justify="left", anchor="w")
    status.pack(fill="x", pady=12)
    button = tk.Button(frame, text="Сохранить и проверить", default="active")
    button.pack(anchor="e")
    timer = root.after(IDLE_MS, root.destroy)

    def send(_event=None):
        # Конец строки прихватывается при копировании; пробелы могут быть частью пароля.
        password = entry.get().strip("\r\n")
        if not password or str(button["state"]) == "disabled":
            return
        root.after_cancel(timer)
        root.unbind("<Return>")
        root.protocol("WM_DELETE_WINDOW", lambda: None)  # вход не прерываем на середине
        button.config(state="disabled")
        entry.delete(0, "end")
        entry.config(state="disabled")
        status.config(text="Проверяю вход, это может занять минуту...")
        done = {}
        # В потоке окна вход «подвешивает» программу, и Windows предлагает её закрыть.
        worker = threading.Thread(target=lambda: done.update(submit(password, save, verify)))
        worker.start()

        def wait():
            if worker.is_alive():
                root.after(100, wait)
                return
            status.config(text=done.pop("text", REFUSED))
            result.update(done)
            root.after(ARM_MS, arm)

        def arm():
            root.protocol("WM_DELETE_WINDOW", root.destroy)
            button.config(text="Закрыть", state="normal", command=root.destroy)
            root.after(SHOW_OK_MS if result["verified"] else SHOW_FAILED_MS, root.destroy)

        wait()

    def paste_any_layout(event):
        # На русской раскладке Tk не узнаёт Ctrl+V: разбираем по коду клавиши.
        if os.name == "nt" and event.keycode == 86 and event.keysym.lower() != "v":
            entry.event_generate("<<Paste>>")
            return "break"

    entry.bind("<Control-KeyPress>", paste_any_layout)
    button.config(command=send)
    root.bind("<Return>", send)
    root.attributes("-topmost", True)
    root.after(100, lambda: (root.focus_force(), entry.focus_set()))
    root.mainloop()
    return result
