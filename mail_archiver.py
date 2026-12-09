#!/usr/bin/env python3
"""
mail_archiver.py - выгрузка почтовых ящиков по IMAP (eml / mbox / maildir)

Запуск без аргументов открывает интерактивный мастер (пароли вводятся скрыто):
  python3 mail_archiver.py

Запуск пакетно, по CSV (email,пароль построчно, без заголовка):
  python3 mail_archiver.py --host imap.zoho.com --csv users.csv --out ./mail_archive --format mbox --zip
  python3 mail_archiver.py --host imap.zoho.com --csv users.csv --skip "Spam,Trash,Спам,Корзина"

Форматы (--format):
  eml      по одному файлу .eml на письмо, структура папок сохраняется (по умолчанию)
  mbox     один файл <Папка>.mbox на папку (mboxrd) - импортируется в Thunderbird, Apple Mail и др.
  maildir  Maildir++ (корень = INBOX, подпапки .Имя.Подимя) - Dovecot, mutt, offlineimap

Что делает:
  - обходит все папки ящика (кроме пропущенных через --skip) и скачивает каждое письмо целиком
  - письма читаются через BODY.PEEK и select readonly: флаг "прочитано" не меняется, на сервере ничего не удаляется
  - можно прерывать (Ctrl+C) и запускать заново: скачанное пропускается; при обрыве - переподключение
  - сверка: каждое письмо с сервера должно быть на диске, иначе ящик помечается "ПРОВЕРЬ ВРУЧНУЮ"
  - index.csv по ящику (дата UTC, папка, от, кому, тема, вложения, файл) - открывается в Excel
  - --zip упаковывает результат в архив и проверяет его целостность
  - итог по всем ящикам в report.txt, код выхода 1, если есть проблемы

Для mbox/maildir письма сначала скачиваются в служебную папку <out>/.work/<ящик> (формат eml), затем
конвертируются. После успешной конвертации служебная папка удаляется (оставить: --keep-eml).

Только стандартная библиотека, Python 3.8+. Пароли нигде не сохраняются и не выводятся.
"""
import argparse
import base64
import csv
import fnmatch
import getpass
import imaplib
import os
import re
import shutil
import socket
import sys
import time
import zipfile
from datetime import timezone
from email import policy
from email.parser import BytesParser
from email.utils import parsedate_to_datetime

CHUNK = 20          # писем за один запрос FETCH
RETRIES = 3         # попыток переподключения при обрыве
TIMEOUT = 120       # секунд ожидания ответа сервера
BAD_CHARS = re.compile(r'[<>:"|?*\\\x00-\x1f]')
RESERVED = re.compile(r"^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", re.I)
FROM_LINE = re.compile(rb"^(>*From )", re.M)

FORMATS = {
    "eml": "по файлу .eml на письмо (папки сохраняются)",
    "mbox": "один .mbox на папку (Thunderbird, Apple Mail)",
    "maildir": "Maildir++ (Dovecot, mutt)",
}
SUFFIX = {"eml": "", "mbox": "_mbox", "maildir": "_maildir"}

PRESETS = {
    "1": ("Zoho Mail (zoho.com)", "imap.zoho.com", 993),
    "2": ("Zoho Mail (zoho.eu)", "imap.zoho.eu", 993),
    "3": ("VK WorkSpace / Mail.ru", "imap.mail.ru", 993),
    "4": ("Другой сервер", None, 993),
}

imaplib._MAXLINE = 10_000_000
try:
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass


# ---------- вспомогательное ----------

def utf7_decode(s):
    """Имена папок IMAP приходят в modified UTF-7."""
    def repl(m):
        b = m.group(1)
        if b == "":
            return "&"
        try:
            b = b.replace(",", "/")
            b += "=" * (-len(b) % 4)
            return base64.b64decode(b).decode("utf-16-be")
        except Exception:
            return m.group(0)
    return re.sub(r"&([^-]*)-", repl, s)


def safe_part(name):
    """Имя файла/папки, безопасное для Linux, macOS и Windows."""
    name = BAD_CHARS.sub("_", name).strip(" .")
    if RESERVED.match(name):
        name = "_" + name
    return name[:120].rstrip(" .") or "_"


def quote(name):
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def list_folders(imap):
    """[(raw_name, delimiter)] только для выбираемых папок."""
    typ, data = imap.list()
    folders = []
    pat = re.compile(rb'\((?P<flags>.*?)\) (?P<delim>"(?:[^"\\]|\\.)*"|NIL) (?P<name>.+)$')
    for line in data or []:
        if not isinstance(line, bytes):
            continue
        m = pat.match(line)
        if not m:
            continue
        flags = m.group("flags")
        if b"\\Noselect" in flags or b"\\NonExistent" in flags:
            continue
        delim = m.group("delim").decode().strip('"')
        name = m.group("name").decode().strip()
        if name.startswith('"') and name.endswith('"'):
            name = name[1:-1].replace('\\"', '"').replace("\\\\", "\\")
        folders.append((name, delim if delim != "NIL" else "/"))
    return folders


def connect(host, port, user, password, use_ssl):
    imap = imaplib.IMAP4_SSL(host, port) if use_ssl else imaplib.IMAP4(host, port)
    try:
        imap.login(user, password)
    except UnicodeEncodeError:  # не-ASCII пароль: LOGIN его не умеет, берём AUTH PLAIN (UTF-8)
        imap.authenticate("PLAIN", lambda _: f"\0{user}\0{password}".encode("utf-8"))
    return imap


def folder_parts(raw_name, delim, used):
    """Путь папки на диске. Разные папки, давшие одно имя (или отличающиеся лишь регистром), разводятся суффиксом."""
    parts = [safe_part(utf7_decode(p)) for p in raw_name.split(delim)] if delim else [safe_part(utf7_decode(raw_name))]
    base, n = parts[-1], 1
    while True:
        key = tuple(p.lower() for p in parts)
        if used.get(key, raw_name) == raw_name:
            used[key] = raw_name
            return parts
        n += 1
        parts[-1] = f"{base}_{n}"


def want_skip(raw_name, delim, patterns):
    if not patterns:
        return False
    dec = utf7_decode(raw_name).lower()
    last = dec.split(delim)[-1] if delim else dec
    return any(fnmatch.fnmatch(dec, p) or fnmatch.fnmatch(last, p) for p in patterns)


# ---------- выгрузка ----------

def find_uid(b):
    m = re.search(rb"UID (\d+)", b) if isinstance(b, bytes) else None
    return m.group(1).decode() if m else None


def save_message(folder_dir, uid, data):
    path = os.path.join(folder_dir, f"{uid}.eml")
    tmp = path + ".part"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)
    try:  # дата файла = дата письма
        hdr = re.search(rb"^Date:\s*(.+)$", data[:20000], re.M | re.I)
        if hdr:
            ts = parsedate_to_datetime(hdr.group(1).decode(errors="ignore").strip()).timestamp()
            os.utime(path, (ts, ts))
    except Exception:
        pass


def fetch_into(imap, uids, folder_dir):
    typ, resp = imap.uid("FETCH", ",".join(uids), "(UID BODY.PEEK[])")
    if typ != "OK":
        raise imaplib.IMAP4.error("FETCH failed")
    wanted = set(uids)
    saved = 0
    for i, item in enumerate(resp):
        if not isinstance(item, tuple):
            continue
        uid = find_uid(item[0])
        if uid is None and i + 1 < len(resp):  # некоторые серверы присылают UID после тела письма
            uid = find_uid(resp[i + 1])
        if uid in wanted and item[1]:
            save_message(folder_dir, uid, item[1])
            saved += 1
    return saved


def sync_folder(imap, raw_name, parts, dest_root):
    """Скачивает все письма папки. Возвращает (на_сервере, есть_на_диске, ошибка_или_None)."""
    label = "/".join(parts)
    folder_dir = os.path.join(dest_root, *parts)
    os.makedirs(folder_dir, exist_ok=True)

    typ, _ = imap.select(quote(raw_name), readonly=True)
    if typ != "OK":
        print(f"    ! не удалось открыть папку {label}")
        return 0, 0, "не удалось открыть папку"

    # UIDVALIDITY: если сервер перенумеровал письма, не смешиваем со старыми файлами
    val = (imap.response("UIDVALIDITY")[1] or [b""])[0]
    val = val.decode() if isinstance(val, bytes) else (val or "")
    marker = os.path.join(folder_dir, ".uidvalidity")
    if val:
        if os.path.exists(marker):
            with open(marker, encoding="utf-8") as f:
                old = f.read().strip()
            if old and old != val:
                folder_dir = f"{folder_dir}_uidv{val}"
                os.makedirs(folder_dir, exist_ok=True)
                marker = os.path.join(folder_dir, ".uidvalidity")
        with open(marker, "w", encoding="utf-8") as f:
            f.write(val)

    typ, data = imap.uid("SEARCH", None, "ALL")
    if typ != "OK":
        return 0, 0, "SEARCH не удался"
    uids = [u.decode() for u in (data[0].split() if data and data[0] else [])]
    total = len(uids)

    todo = [u for u in uids if not os.path.exists(os.path.join(folder_dir, f"{u}.eml"))]
    done = total - len(todo)

    for i in range(0, len(todo), CHUNK):
        chunk = todo[i:i + CHUNK]
        try:
            done += fetch_into(imap, chunk, folder_dir)
        except imaplib.IMAP4.abort:
            raise  # соединение оборвано - пусть переподключается верхний уровень
        except imaplib.IMAP4.error:
            for u in chunk:  # одно письмо сломало пакет: пробуем по одному
                try:
                    done += fetch_into(imap, [u], folder_dir)
                except imaplib.IMAP4.abort:
                    raise
                except imaplib.IMAP4.error:
                    pass
        print(f"    {label}: {done}/{total}", end="\r", flush=True)

    present = sum(1 for u in uids if os.path.exists(os.path.join(folder_dir, f"{u}.eml")))
    print(f"    {label}: {present}/{total}      ")
    return total, present, None


# ---------- конвертация форматов ----------

def uid_key(fn):
    stem = fn[:-4]
    return (0, int(stem)) if stem.isdigit() else (1, stem)


def mbox_rel(parts):
    return os.path.join(*parts[:-1], parts[-1] + ".mbox")


def maildir_rel(parts):
    p = parts[1:] if parts[0].upper() == "INBOX" else parts
    return "." + ".".join(x.replace(".", "_") for x in p) if p else ""


def mbox_from_line(mtime):
    days = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    mons = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    t = time.gmtime(mtime)
    return (f"From MAILER-DAEMON {days[t.tm_wday]} {mons[t.tm_mon - 1]} {t.tm_mday:2d} "
            f"{t.tm_hour:02d}:{t.tm_min:02d}:{t.tm_sec:02d} {t.tm_year}\n").encode()


def mbox_append(f, data, mtime):
    """mboxrd: строки 'From ' экранируются '>', перевод строки LF."""
    data = FROM_LINE.sub(rb">\1", data.replace(b"\r\n", b"\n"))
    if not data.endswith(b"\n"):
        data += b"\n"
    f.write(mbox_from_line(mtime))
    f.write(data)
    f.write(b"\n")


def export_tree(work, dest, fmt):
    """Конвертирует дерево .eml из work в mbox/maildir внутри dest. Возвращает число писем."""
    if os.path.isdir(dest):
        shutil.rmtree(dest)
    os.makedirs(dest)
    count = 0
    for root, dirs, files in os.walk(work):
        dirs.sort()
        emls = sorted((f for f in files if f.endswith(".eml")), key=uid_key)
        rel = os.path.relpath(root, work)
        if not emls or rel == ".":
            continue
        parts = rel.split(os.sep)
        if fmt == "mbox":
            target = os.path.join(dest, mbox_rel(parts))
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with open(target, "wb") as out:
                for fn in emls:
                    path = os.path.join(root, fn)
                    with open(path, "rb") as src:
                        mbox_append(out, src.read(), os.path.getmtime(path))
                    count += 1
        else:  # maildir
            mdir = os.path.join(dest, maildir_rel(parts))
            for sub in ("cur", "new", "tmp"):
                os.makedirs(os.path.join(mdir, sub), exist_ok=True)
            if mdir != dest:
                open(os.path.join(mdir, "maildirfolder"), "a").close()
            for fn in emls:
                path = os.path.join(root, fn)
                name = f"{int(os.path.getmtime(path))}.{fn[:-4]}.archiver:2,"
                shutil.copy2(path, os.path.join(mdir, "cur", name))
                count += 1
    return count


# ---------- индекс ----------

def build_index(work, dest, fmt):
    """index.csv по всем письмам ящика. Открывается в Excel (UTF-8 с BOM)."""
    rows = []
    for root, _, files in os.walk(work):
        parts = os.path.relpath(root, work).split(os.sep)
        for fn in files:
            if not fn.endswith(".eml"):
                continue
            path = os.path.join(root, fn)
            rel = os.path.relpath(path, work)
            folder = "/".join(parts)
            if fmt == "eml":
                where = rel
            elif fmt == "mbox":
                where = mbox_rel(parts)
            else:
                where = os.path.join(maildir_rel(parts), "cur")
            try:
                with open(path, "rb") as f:
                    msg = BytesParser(policy=policy.default).parse(f)
                names = []
                for part in msg.iter_attachments():
                    n = part.get_filename()
                    if n:
                        names.append(str(n))
                raw_date = str(msg.get("Date", "") or "")
                try:
                    dt = parsedate_to_datetime(raw_date)
                    if dt.tzinfo:
                        dt = dt.astimezone(timezone.utc)
                    date = dt.strftime("%Y-%m-%d %H:%M")
                except Exception:
                    date = raw_date
                rows.append([date, folder, str(msg.get("From", "") or ""), str(msg.get("To", "") or ""),
                             str(msg.get("Subject", "") or ""), "; ".join(names), where])
            except Exception as e:
                rows.append(["", folder, "", "", f"[не удалось разобрать: {e}]", "", where])
            if len(rows) % 1000 == 0:
                print(f"  индекс: {len(rows)}...", end="\r", flush=True)
    rows.sort(key=lambda r: r[0])
    with open(os.path.join(dest, "index.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Дата (UTC)", "Папка", "От", "Кому", "Тема", "Вложения", "Файл"])
        w.writerows(rows)
    return len(rows)


# ---------- архив ----------

def make_zip_checked(final, out_dir):
    """Пакует папку в zip и проверяет: архив читается, число файлов совпадает."""
    archive = shutil.make_archive(final, "zip", root_dir=out_dir, base_dir=os.path.basename(final))
    with zipfile.ZipFile(archive) as z:
        bad = z.testzip()
        in_zip = sum(1 for i in z.infolist() if not i.is_dir())
    on_disk = sum(len(fs) for _, _, fs in os.walk(final))
    if bad or in_zip != on_disk:
        raise RuntimeError(f"архив не прошёл проверку (битый файл: {bad}, в архиве {in_zip} из {on_disk})")
    return archive


# ---------- один ящик ----------

def archive_account(cfg, user, password):
    """Возвращает (текст_для_отчёта, успех)."""
    fmt, out = cfg["format"], cfg["out"]
    name = safe_part(user)
    final = os.path.join(out, name + SUFFIX[fmt])
    work = final if fmt == "eml" else os.path.join(out, ".work", name)
    os.makedirs(work, exist_ok=True)
    print(f"\n=== {user} [{fmt}] ===")

    results = {}      # raw_name -> (label, total, present, err)
    skipped = []
    seen_skip = set()
    used = {}
    parts_of = {}
    last_err = None

    for attempt in range(1, RETRIES + 1):
        try:
            imap = connect(cfg["host"], cfg["port"], user, password, cfg["use_ssl"])
        except imaplib.IMAP4.abort as e:
            last_err = e
            print(f"  ! обрыв при подключении (попытка {attempt}/{RETRIES}): {e}")
            if attempt < RETRIES:
                time.sleep(5 * attempt)
            continue
        except imaplib.IMAP4.error as e:  # сервер отверг логин/пароль - повторять бессмысленно
            last_err = f"авторизация не прошла: {e}"
            print(f"  ! {last_err}")
            break
        except Exception as e:
            last_err = e
            print(f"  ! не удалось подключиться (попытка {attempt}/{RETRIES}): {e}")
            if attempt < RETRIES:
                time.sleep(5 * attempt)
            continue

        try:
            for raw_name, delim in list_folders(imap):
                if raw_name in results or raw_name in seen_skip:
                    continue
                if want_skip(raw_name, delim, cfg["skip"]):
                    seen_skip.add(raw_name)
                    skipped.append(utf7_decode(raw_name))
                    continue
                if raw_name not in parts_of:
                    parts_of[raw_name] = folder_parts(raw_name, delim, used)
                parts = parts_of[raw_name]
                total, present, err = sync_folder(imap, raw_name, parts, work)
                results[raw_name] = ("/".join(parts), total, present, err)
            last_err = None
            try:
                imap.logout()
            except Exception:
                pass
            break
        except Exception as e:
            last_err = e
            print(f"  ! ошибка (попытка {attempt}/{RETRIES}): {e}")
            try:
                imap.logout()
            except Exception:
                pass
            if attempt < RETRIES:
                time.sleep(5 * attempt)

    server_total = sum(r[1] for r in results.values())
    local_total = sum(r[2] for r in results.values())
    problems = [r for r in results.values() if r[3] or r[2] < r[1]]
    ok = last_err is None and not problems

    if skipped:
        print(f"  пропущено папок: {len(skipped)} ({', '.join(skipped)})")

    if last_err is None:  # сервер отработал целиком: собираем результат из того, что есть
        try:
            if fmt == "eml":
                if cfg["index"]:
                    print(f"  индекс: {build_index(work, final, fmt)} писем -> index.csv      ")
            else:
                tmp = final + ".tmp"
                n = export_tree(work, tmp, fmt)
                if cfg["index"]:
                    build_index(work, tmp, fmt)
                if os.path.isdir(final):
                    shutil.rmtree(final)
                os.replace(tmp, final)
                print(f"  {fmt}: {n} писем -> {final}")
                if ok and not cfg["keep_eml"]:
                    shutil.rmtree(work, ignore_errors=True)
                    try:
                        os.rmdir(os.path.join(out, ".work"))
                    except OSError:
                        pass
        except Exception as e:
            last_err, ok = e, False
            print(f"  ! ошибка при формировании результата: {e}")

    line = f"{user} [{fmt}]: на сервере {server_total}, сохранено {local_total} -> {'OK' if ok else 'ПРОВЕРЬ ВРУЧНУЮ'}"
    if last_err is not None:
        line += f" ({last_err})"
    for label, total, present, err in problems:
        line += f"\n    папка {label}: {present}/{total}" + (f" ({err})" if err else "")
    if skipped:
        line += f"\n    пропущены папки: {', '.join(skipped)}"
    print(line)

    if ok and cfg["zip"]:
        try:
            archive = make_zip_checked(final, out)
            print(f"  архив: {archive} ({os.path.getsize(archive) / 1024 / 1024:.1f} МБ), проверен")
            if cfg["delete_after_zip"]:
                shutil.rmtree(final)
        except Exception as e:
            ok = False
            line += f"\n    zip: {e}"
            print(f"  ! zip: {e}")
    return line, ok


# ---------- интерактивный мастер ----------

def ask_password(prompt):
    """Ввод пароля со звёздочками. Backspace стирает, Ctrl+C прерывает. Без терминала - обычный getpass."""
    if not (sys.stdin.isatty() and sys.stdout.isatty()):
        return getpass.getpass(prompt)
    sys.stdout.write(prompt)
    sys.stdout.flush()
    chars = []

    def feed(ch):
        """True - ввод закончен."""
        if ch in ("\r", "\n"):
            return True
        if ch == "\x03":
            raise KeyboardInterrupt
        if ch == "\x04" and not chars:
            raise EOFError
        if ch in ("\x7f", "\b"):
            if chars:
                chars.pop()
                sys.stdout.write("\b \b")
        elif ch >= " ":
            chars.append(ch)
            sys.stdout.write("*")
        sys.stdout.flush()
        return False

    try:
        if os.name == "nt":
            import msvcrt
            while True:
                ch = msvcrt.getwch()
                if ch in ("\x00", "\xe0"):  # служебные клавиши (стрелки и т.п.)
                    msvcrt.getwch()
                    continue
                if feed(ch):
                    break
        else:
            import termios
            import tty
            fd = sys.stdin.fileno()
            old = termios.tcgetattr(fd)
            try:
                tty.setcbreak(fd)
                while True:
                    ch = sys.stdin.read(1)
                    if not ch or feed(ch):
                        break
            finally:
                termios.tcsetattr(fd, termios.TCSADRAIN, old)
    finally:
        sys.stdout.write("\n")
        sys.stdout.flush()
    return "".join(chars)


def ask(prompt, default=None):
    suffix = f" [{default}]" if default else ""
    val = input(f"{prompt}{suffix}: ").strip()
    return val or (default or "")


def ask_yes(prompt, default=True):
    d = "Д/н" if default else "д/Н"
    val = input(f"{prompt} [{d}]: ").strip().lower()
    if not val:
        return default
    return val in ("д", "да", "y", "yes")


def parse_skip(text):
    return [p.strip().lower() for p in re.split(r"[,;]", text or "") if p.strip()]


def wizard():
    print("=== Выгрузка почтовых ящиков ===\n")
    print("Почтовый сервис:")
    for k, (name, host, _) in PRESETS.items():
        print(f"  {k}) {name}" + (f"  ({host})" if host else ""))
    choice = ask("Выбор", "1")
    name, host, port = PRESETS.get(choice, PRESETS["4"])
    use_ssl = True
    if host is None:
        host = ask("IMAP-сервер")
        port = int(ask("Порт", "993"))
        use_ssl = ask_yes("Использовать SSL", True)

    print("\nФормат выгрузки:")
    keys = list(FORMATS)
    for i, k in enumerate(keys, 1):
        print(f"  {i}) {k:8} {FORMATS[k]}")
    sel = ask("Выбор", "1")
    fmt = keys[int(sel) - 1] if sel.isdigit() and 1 <= int(sel) <= len(keys) else "eml"

    out = ask("Папка для архивов", "./mail_archive")
    skip = parse_skip(ask("Пропустить папки (через запятую, напр. Spam,Trash,Спам,Корзина; Enter - ничего)", ""))

    accounts = []
    print("\nОткуда взять ящики:\n  1) ввести вручную\n  2) из CSV-файла (email,пароль)")
    if ask("Выбор", "1") == "2":
        accounts = read_csv(ask("Путь к CSV"))
    else:
        print("Пустой email - закончить ввод.")
        while True:
            user = input("  Email ящика: ").strip()
            if not user:
                break
            accounts.append((user, ask_password("  Пароль: ")))

    keep_eml = fmt != "eml" and ask_yes("Оставить служебную папку с .eml (нужна для дозагрузки в будущем)", False)
    make_zip = ask_yes("Упаковать каждый ящик в zip", True)
    delete_after = make_zip and ask_yes("Удалить распакованную папку после успешной упаковки", False)
    return dict(host=host, port=port, use_ssl=use_ssl, out=out, accounts=accounts, format=fmt, skip=skip,
                keep_eml=keep_eml, zip=make_zip, delete_after_zip=delete_after, index=True, timeout=TIMEOUT)


def read_csv(path):
    try:
        if os.stat(path).st_mode & 0o077:
            print(f"! Внимание: {path} доступен другим пользователям (в нём пароли). Рекомендуется: chmod 600 {path}")
    except OSError:
        pass
    accounts = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.reader(f):
            if len(row) < 2 or row[0].strip().startswith("#"):
                continue
            accounts.append((row[0].strip(), ",".join(row[1:]).strip()))
    return accounts


# ---------- main ----------

def main():
    ap = argparse.ArgumentParser(description="Выгрузка IMAP-ящиков в eml/mbox/maildir (без аргументов - интерактивный мастер)")
    ap.add_argument("--host", help="IMAP-сервер, напр. imap.zoho.com")
    ap.add_argument("--port", type=int, default=993)
    ap.add_argument("--plain", action="store_true", help="без SSL (порт 143, только для внутренних серверов)")
    ap.add_argument("--csv", help="файл email,пароль построчно")
    ap.add_argument("--out", default="./mail_archive")
    ap.add_argument("--format", choices=list(FORMATS), default="eml", help="формат выгрузки (по умолчанию eml)")
    ap.add_argument("--skip", default="", help="папки, которые не качать: через запятую, поддерживаются маски (Spam,Trash,Спам*)")
    ap.add_argument("--keep-eml", action="store_true", help="для mbox/maildir оставить служебную папку с .eml")
    ap.add_argument("--no-index", action="store_true", help="не строить index.csv (быстрее на больших ящиках)")
    ap.add_argument("--timeout", type=int, default=TIMEOUT, help="таймаут сети, сек (по умолчанию %(default)s)")
    ap.add_argument("--zip", action="store_true", help="упаковать каждый ящик в zip")
    ap.add_argument("--delete-after-zip", action="store_true",
                    help="удалить распакованную папку после успешной упаковки")
    args = ap.parse_args()

    if not args.host:
        cfg = wizard()
    else:
        if not args.csv:
            ap.error("с --host нужен --csv (или запусти без аргументов для мастера)")
        cfg = dict(host=args.host, port=args.port, use_ssl=not args.plain, out=args.out,
                   accounts=read_csv(args.csv), format=args.format, skip=parse_skip(args.skip),
                   keep_eml=args.keep_eml, zip=args.zip, delete_after_zip=args.delete_after_zip,
                   index=not args.no_index, timeout=args.timeout)

    if not cfg["accounts"]:
        print("Не указано ни одного ящика.")
        sys.exit(2)

    socket.setdefaulttimeout(cfg["timeout"])
    os.makedirs(cfg["out"], mode=0o700, exist_ok=True)
    try:
        if shutil.disk_usage(cfg["out"]).free < 1 << 30:
            print("! Внимание: на диске меньше 1 ГБ свободного места.")
    except OSError:
        pass

    report, bad = [], 0
    interrupted = False
    try:
        for user, password in cfg["accounts"]:
            line, ok = archive_account(cfg, user, password)
            report.append(line)
            bad += not ok
    except KeyboardInterrupt:
        interrupted = True
        print("\nПрервано. Скачанное сохранено, при следующем запуске выгрузка продолжится.")
        report.append("ПРЕРВАНО пользователем")

    rep_path = os.path.join(cfg["out"], "report.txt")
    with open(rep_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report) + "\n")
    print(f"\nОтчёт: {rep_path}")
    if interrupted:
        sys.exit(130)
    if bad:
        print(f"Требуют проверки: {bad} из {len(report)}")
        sys.exit(1)
    print("Все ящики выгружены и сверены.")


if __name__ == "__main__":
    main()
