import streamlit as st
import imaplib
import email
from email.header import decode_header
from email.utils import parsedate_to_datetime
import pandas as pd
from io import BytesIO
from datetime import datetime, date
import re

st.set_page_config(page_title="IMAP → Excel", page_icon="📧", layout="wide")

st.title("📧 IMAP Email Exporter")
st.caption("Подключитесь к почте и выгрузите письма в Excel")

# ── Connection ──────────────────────────────────────────────────────────────
PRESETS = {
    "Gmail":          {"host": "imap.gmail.com",        "port": 993, "ssl": True},
    "Яндекс":         {"host": "imap.yandex.ru",        "port": 993, "ssl": True},
    "Mail.ru":        {"host": "imap.mail.ru",          "port": 993, "ssl": True},
    "Outlook/Office": {"host": "outlook.office365.com", "port": 993, "ssl": True},
    "Rambler":        {"host": "imap.rambler.ru",       "port": 993, "ssl": True},
    "Yahoo":          {"host": "imap.mail.yahoo.com",   "port": 993, "ssl": True},
    "Свой сервер":    {"host": "",                      "port": 993, "ssl": True},
}

with st.sidebar:
    st.header("🔌 Подключение")
    preset_name = st.selectbox("Сервис", list(PRESETS.keys()))
    preset = PRESETS[preset_name]

    imap_host = st.text_input("IMAP сервер", value=preset["host"])
    imap_port = st.number_input("Порт", value=preset["port"], step=1)
    use_ssl   = st.checkbox("SSL", value=preset["ssl"])
    username  = st.text_input("Email / логин")
    password  = st.text_input("Пароль", type="password")

    st.divider()
    st.header("📂 Папка")
    folder = st.text_input("Папка", value="INBOX")

    st.divider()
    st.header("📅 Фильтры")
    date_from = st.date_input("Дата с",  value=None)
    date_to   = st.date_input("Дата по", value=None)
    filter_from    = st.text_input("От кого (содержит)", placeholder="boss@company.com")
    filter_to      = st.text_input("Кому (содержит)",    placeholder="me@company.com")
    filter_subject = st.text_input("Тема (содержит)",    placeholder="отчёт")
    max_emails = st.number_input("Максимум писем", min_value=1, max_value=5000, value=200)

    st.divider()
    st.header("📋 Поля для экспорта")
    col_date    = st.checkbox("Дата",        value=True)
    col_from    = st.checkbox("От кого",     value=True)
    col_to      = st.checkbox("Кому",        value=True)
    col_cc      = st.checkbox("Копия (CC)",  value=False)
    col_subject = st.checkbox("Тема",        value=True)
    col_body    = st.checkbox("Текст письма (первые 500 симв.)", value=False)
    col_size    = st.checkbox("Размер (байт)", value=False)


def decode_str(raw):
    """Decode email header string."""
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
    """Extract plain-text body."""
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


def build_imap_search(date_from, date_to, filter_from, filter_to, filter_subject):
    """Build IMAP SEARCH criteria string."""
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
        # Auto column width
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
        # Header style
        from openpyxl.styles import Font, PatternFill, Alignment
        header_fill = PatternFill("solid", start_color="1F3864")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF", name="Arial")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
    return buf.getvalue()


# ── Main action ─────────────────────────────────────────────────────────────
if st.button("🚀 Загрузить письма", type="primary", use_container_width=True):
    if not imap_host or not username or not password:
        st.error("Заполните сервер, логин и пароль.")
        st.stop()

    with st.spinner("Подключаемся к серверу..."):
        try:
            if use_ssl:
                mail = imaplib.IMAP4_SSL(imap_host, imap_port)
            else:
                mail = imaplib.IMAP4(imap_host, imap_port)
            mail.login(username, password)
        except Exception as e:
            st.error(f"Ошибка подключения: {e}")
            st.stop()

    with st.spinner("Ищем письма..."):
        try:
            mail.select(f'"{folder}"')
            criteria = build_imap_search(date_from, date_to, filter_from, filter_to, filter_subject)
            try:
                status, data = mail.search("UTF-8", criteria.encode("utf-8"))
            except Exception:
                # fallback: some servers don't support CHARSET UTF-8
                status, data = mail.search(None, criteria.encode("utf-8"))
            if status != "OK":
                st.error("Не удалось выполнить поиск.")
                st.stop()
        except Exception as e:
            st.error(f"Ошибка поиска: {e}")
            st.stop()

    ids = data[0].split()
    total_found = len(ids)

    if total_found == 0:
        st.warning("Письма по заданным фильтрам не найдены.")
        mail.logout()
        st.stop()

    # newest first, limit
    ids = ids[::-1][:max_emails]

    records = []
    progress = st.progress(0, text="Загружаем письма…")

    for i, msg_id in enumerate(ids):
        try:
            fetch_parts = "(RFC822.SIZE BODY.PEEK[HEADER.FIELDS (DATE FROM TO CC SUBJECT)])"
            if col_body:
                fetch_parts = "(RFC822.SIZE RFC822)"
            _, msg_data = mail.fetch(msg_id, fetch_parts)
            if not msg_data or not msg_data[0]:
                continue

            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)

            row = {}
            if col_date:
                try:
                    row["Дата"] = parsedate_to_datetime(msg.get("Date", "")).strftime("%Y-%m-%d %H:%M")
                except Exception:
                    row["Дата"] = msg.get("Date", "")
            if col_from:
                row["От кого"] = decode_str(msg.get("From", ""))
            if col_to:
                row["Кому"] = decode_str(msg.get("To", ""))
            if col_cc:
                row["Копия"] = decode_str(msg.get("Cc", ""))
            if col_subject:
                row["Тема"] = decode_str(msg.get("Subject", ""))
            if col_body:
                row["Текст"] = get_body(msg)
            if col_size:
                row["Размер"] = int(msg_data[0][0].decode().split()[-1].rstrip(")"))

            records.append(row)
        except Exception:
            continue

        progress.progress((i + 1) / len(ids), text=f"Загружено {i+1} из {len(ids)}…")

    mail.logout()
    progress.empty()

    if not records:
        st.warning("Не удалось разобрать ни одного письма.")
        st.stop()

    df = pd.DataFrame(records)

    st.success(f"✅ Найдено всего: **{total_found}**, загружено: **{len(df)}**")
    st.dataframe(df, use_container_width=True, height=400)

    excel_bytes = to_excel(df)
    filename = f"emails_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    st.download_button(
        label="⬇️ Скачать Excel",
        data=excel_bytes,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )