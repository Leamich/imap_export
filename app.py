import streamlit as st
import imaplib
import email
from email.header import decode_header
from email.utils import parsedate_to_datetime
import pandas as pd
from io import BytesIO
from datetime import datetime

st.set_page_config(page_title="IMAP → Excel", page_icon="📧", layout="wide")

st.title("📧 IMAP Email Exporter")
st.caption("Подключитесь к почте и выгрузите письма в Excel")

PRESETS = {
    "Gmail":          {"host": "imap.gmail.com",        "port": 993, "ssl": True},
    "Яндекс":         {"host": "imap.yandex.ru",        "port": 993, "ssl": True},
    "Mail.ru":        {"host": "imap.mail.ru",          "port": 993, "ssl": True},
    "Outlook/Office": {"host": "outlook.office365.com", "port": 993, "ssl": True},
    "Rambler":        {"host": "imap.rambler.ru",       "port": 993, "ssl": True},
    "Yahoo":          {"host": "imap.mail.yahoo.com",   "port": 993, "ssl": True},
    "Свой сервер":    {"host": "",                      "port": 993, "ssl": True},
}


def connect(host, port, ssl, user, pwd):
    m = imaplib.IMAP4_SSL(host, port) if ssl else imaplib.IMAP4(host, port)
    m.login(user, pwd)
    return m


def decode_imap_utf7(s):
    """Decode IMAP modified UTF-7 folder names."""
    import base64
    res = []
    i = 0
    while i < len(s):
        if s[i] == '&':
            j = s.index('-', i + 1)
            b64 = s[i+1:j].replace(',', '/')
            if b64 == '':
                res.append('&')
            else:
                padded = b64 + '=' * (-len(b64) % 4)
                res.append(base64.b64decode(padded).decode('utf-16-be'))
            i = j + 1
        else:
            res.append(s[i])
            i += 1
    return ''.join(res)


def encode_imap_utf7(s):
    """Encode folder name back to IMAP modified UTF-7."""
    import base64
    res = []
    buf = []
    for ch in s:
        if ord(ch) in range(0x20, 0x7f) and ch != '&':
            if buf:
                b64 = base64.b64encode(''.join(buf).encode('utf-16-be')).decode().replace('/', ',').rstrip('=')
                res.append(f'&{b64}-')
                buf = []
            res.append(ch)
        elif ch == '&':
            if buf:
                b64 = base64.b64encode(''.join(buf).encode('utf-16-be')).decode().replace('/', ',').rstrip('=')
                res.append(f'&{b64}-')
                buf = []
            res.append('&-')
        else:
            buf.append(ch)
    if buf:
        b64 = base64.b64encode(''.join(buf).encode('utf-16-be')).decode().replace('/', ',').rstrip('=')
        res.append(f'&{b64}-')
    return ''.join(res)


def load_folders(m):
    import re
    _, folder_list = m.list()
    parsed = []
    for f in folder_list:
        decoded = f.decode("utf-8", errors="replace") if isinstance(f, bytes) else f
        match = re.search(r'"([^"]+)"\s*$', decoded)
        if match:
            name = match.group(1)
        else:
            match = re.search(r'[/"]\s+(\S+)\s*$', decoded)
            name = match.group(1).strip('"') if match else decoded.strip().split()[-1].strip('"')
        if name:
            try:
                parsed.append(decode_imap_utf7(name))
            except Exception:
                parsed.append(name)
    return sorted(set(p for p in parsed if p))


def decode_str(raw):
    if not raw:
        return ""
    parts = decode_header(raw)
    result = []
    for part, enc in parts:
        if isinstance(part, bytes):
            result.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            result.append(str(part))
    return " ".join(result)


def get_body(msg, max_chars=500):
    if msg.is_multipart():
        for part in msg.walk():
            ct = part.get_content_type()
            cd = str(part.get("Content-Disposition", ""))
            if ct == "text/plain" and "attachment" not in cd:
                charset = part.get_content_charset() or "utf-8"
                try:
                    return part.get_payload(decode=True).decode(charset, errors="replace")[:max_chars]
                except Exception:
                    return ""
    else:
        charset = msg.get_content_charset() or "utf-8"
        try:
            return msg.get_payload(decode=True).decode(charset, errors="replace")[:max_chars]
        except Exception:
            return ""
    return ""


def build_search(date_from, date_to, filter_from, filter_to, filter_subject):
    criteria = []
    if date_from:
        criteria.append(f'SINCE "{date_from.strftime("%d-%b-%Y")}"')
    if date_to:
        criteria.append(f'BEFORE "{date_to.strftime("%d-%b-%Y")}"')
    if filter_from:
        criteria.append(f'FROM "{filter_from}"')
    if filter_to:
        criteria.append(f'TO "{filter_to}"')
    if filter_subject:
        criteria.append(f'SUBJECT "{filter_subject}"')
    return "(" + " ".join(criteria) + ")" if criteria else "ALL"


def to_excel(df):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Письма")
        ws = writer.sheets["Письма"]
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
        from openpyxl.styles import Font, PatternFill, Alignment
        header_fill = PatternFill("solid", start_color="1F3864")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF", name="Arial")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
    return buf.getvalue()


# ── Sidebar: credentials ─────────────────────────────────────────────────────
with st.sidebar:
    st.header("🔌 Подключение")
    preset_name = st.selectbox("Сервис", list(PRESETS.keys()))
    preset = PRESETS[preset_name]

    imap_host = st.text_input("IMAP сервер", value=preset["host"])
    imap_port = st.number_input("Порт", value=preset["port"], step=1)
    use_ssl   = st.checkbox("SSL", value=preset["ssl"])
    username  = st.text_input("Email / логин")
    password  = st.text_input("Пароль", type="password")

    login_btn = st.button("🔑 Войти", type="primary", use_container_width=True)

    if login_btn:
        if not imap_host or not username or not password:
            st.error("Заполните все поля.")
        else:
            with st.spinner("Подключаемся..."):
                try:
                    m = connect(imap_host, int(imap_port), use_ssl, username, password)
                    st.session_state["folders"] = load_folders(m)
                    st.session_state["logged_in"] = True
                    st.session_state["conn_params"] = {
                        "host": imap_host, "port": int(imap_port),
                        "ssl": use_ssl, "user": username, "pwd": password,
                    }
                    m.logout()
                    st.rerun()
                except Exception as e:
                    st.session_state["logged_in"] = False
                    st.error(f"Ошибка: {e}")

    if st.session_state.get("logged_in"):
        if st.button("🚪 Выйти", use_container_width=True):
            for k in ["logged_in", "folders", "conn_params"]:
                st.session_state.pop(k, None)
            st.rerun()


# ── Main area: filters + export ──────────────────────────────────────────────
if not st.session_state.get("logged_in"):
    st.info("Введите данные для подключения в боковой панели и нажмите **Войти**.")
    st.stop()

folders = st.session_state["folders"]

st.subheader("📂 Папка и фильтры")

col1, col2 = st.columns([2, 3])

with col1:
    all_folders = st.checkbox("🔍 Все папки", value=False)
    folder = st.selectbox("Папка", folders,
                          index=folders.index("INBOX") if "INBOX" in folders else 0,
                          disabled=all_folders)
    max_emails = st.number_input("Максимум писем", min_value=1, max_value=5000, value=200)

with col2:
    date_col1, date_col2 = st.columns(2)
    date_from = date_col1.date_input("Дата с",  value=None)
    date_to   = date_col2.date_input("Дата по", value=None)
    filter_from    = st.text_input("От кого (содержит)", placeholder="boss@company.com")
    filter_to      = st.text_input("Кому (содержит)",    placeholder="me@company.com")
    filter_subject = st.text_input("Тема (содержит)",    placeholder="отчёт")

st.subheader("📋 Поля для экспорта")
ec1, ec2, ec3, ec4, ec5, ec6 = st.columns(6)
col_date    = ec1.checkbox("Дата",        value=True)
col_from    = ec2.checkbox("От кого",     value=True)
col_to      = ec3.checkbox("Кому",        value=True)
col_cc      = ec4.checkbox("Копия (CC)",  value=False)
col_subject = ec5.checkbox("Тема",        value=True)
col_body    = ec6.checkbox("Текст (500 симв.)", value=False)

st.divider()

if st.button("🚀 Загрузить письма", type="primary", use_container_width=True):
    p = st.session_state["conn_params"]
    with st.spinner("Подключаемся..."):
        try:
            mail = connect(p["host"], p["port"], p["ssl"], p["user"], p["pwd"])
        except Exception as e:
            st.error(f"Ошибка подключения: {e}")
            st.stop()

    criteria = build_search(date_from, date_to, filter_from, filter_to, filter_subject)
    search_folders = folders if all_folders else [folder]
    records = []
    total_found = 0
    progress = st.progress(0, text="Ищем…")

    for fi, f_name in enumerate(search_folders):
        try:
            encoded_folder = encode_imap_utf7(f_name)
            rv, _ = mail.select(f'"{encoded_folder}"', readonly=True)
            if rv != "OK":
                continue
            try:
                status, data = mail.search("UTF-8", criteria.encode("utf-8"))
            except Exception:
                status, data = mail.search(None, criteria.encode("utf-8"))
            if status != "OK":
                continue
            ids = data[0].split()
            if not ids:
                continue
            total_found += len(ids)
            ids = ids[::-1][:max(1, max_emails - len(records))]
            for msg_id in ids:
                if len(records) >= max_emails:
                    break
                try:
                    fetch_parts = "(RFC822.SIZE BODY.PEEK[HEADER.FIELDS (DATE FROM TO CC SUBJECT)])"
                    if col_body:
                        fetch_parts = "(RFC822.SIZE RFC822)"
                    _, msg_data = mail.fetch(msg_id, fetch_parts)
                    if not msg_data or not msg_data[0]:
                        continue
                    msg = email.message_from_bytes(msg_data[0][1])
                    row = {}
                    if all_folders: row["Папка"] = f_name
                    if col_date:
                        try:
                            row["Дата"] = parsedate_to_datetime(msg.get("Date", "")).strftime("%Y-%m-%d %H:%M")
                        except Exception:
                            row["Дата"] = msg.get("Date", "")
                    if col_from:    row["От кого"] = decode_str(msg.get("From", ""))
                    if col_to:      row["Кому"]    = decode_str(msg.get("To", ""))
                    if col_cc:      row["Копия"]   = decode_str(msg.get("Cc", ""))
                    if col_subject: row["Тема"]    = decode_str(msg.get("Subject", ""))
                    if col_body:    row["Текст"]   = get_body(msg)
                    records.append(row)
                except Exception:
                    continue
        except Exception:
            continue
        if all_folders:
            progress.progress((fi + 1) / len(search_folders),
                              text=f"Папка {fi+1}/{len(search_folders)}: {f_name} — найдено {len(records)}")
        else:
            progress.progress(min(len(records) / max_emails, 1.0),
                              text=f"Загружено {len(records)}…")

    mail.logout()
    progress.empty()

    if not records:
        st.warning("Не удалось разобрать ни одного письма.")
        st.stop()

    df = pd.DataFrame(records)
    st.success(f"✅ Найдено всего: **{total_found}**, загружено: **{len(df)}**")
    st.dataframe(df, use_container_width=True, height=400)

    excel_bytes = to_excel(df)
    st.download_button(
        label="⬇️ Скачать Excel",
        data=excel_bytes,
        file_name=f"emails_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )