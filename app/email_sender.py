# app/email_sender.py

import os
import re
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formataddr
from string import Template

import pandas as pd

# SMTP settings
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.yandex.ru")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))
SMTP_PROTOCOL = os.getenv("SMTP_PROTOCOL", "SSL").upper()
SMTP_TIMEOUT = float(os.getenv("SMTP_TIMEOUT", "30"))


MALL_PREFIXES = ("ТЦ", "ТРЦ", "ТРК", "ТД", "ТК", "Молл", "ТВК", "МТЦ", "МЦ")


def normalize_rim_type(value):
    value = str(value).strip().lower()
    if value in {"static", "статик"}:
        return "static"
    if value in {"digital", "dooh", "digital indoor", "dooh, digital indoor", "digital indoor, dooh"}:
        return "digital"
    return "digital"


def stringify_cell(value):
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text

def format_rim_entry(row):
    """Format a rim row using whatever columns are available."""
    rim_type = normalize_rim_type(row.get("type", "digital"))
    rim = str(row.get("rim", "")).strip()
    size = str(row.get("size", "")).strip()
    link = str(row.get("link", "")).strip()
    min_ = stringify_cell(row.get("min", ""))
    sec = stringify_cell(row.get("sec", ""))
    num = stringify_cell(row.get("num", ""))

    parts = [p for p in [rim] if p]
    if num and size:
        parts.append(f"{num} шт. {size}")
    if rim_type == "digital" and sec and min_:
        parts.append(f"(ролик {sec}сек в блоке {min_} мин.)")
    elif rim_type == "digital" and sec:
        parts.append(f"(ролик {sec}сек)")
    if link:
        parts.append(f", фото: {link}")

    return " ".join(parts).strip().replace(" ,", ",")


def normalize_mall_column(mall_series, add_prefix=True):
    """Normalize mall names and optionally add a ТЦ prefix."""
    cleaned = (
        mall_series.fillna("")
        .astype(str)
        .str.replace(r'[«»"]', "", regex=True)
        .str.strip()
    )

    if not add_prefix:
        return cleaned

    pat = r"^(?:" + "|".join(MALL_PREFIXES) + r")\b"
    mask = (~cleaned.str.match(pat, case=False, na=False)) & (cleaned != "")
    cleaned = cleaned.copy()
    cleaned.loc[mask] = "ТЦ " + cleaned.loc[mask]
    return cleaned


def get_contacts_from_excel(filepath, template_text=None, doc=None, add_prefix=True):
    df = pd.read_excel(filepath)
    if "email" not in df.columns:
        raise ValueError("❌ Нет обязательного столбца: email")

    df = df.fillna("").astype(str).apply(lambda x: x.str.strip())

    email_regex = r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$"

    for col in ["email", "name", "mall", "city", "rim", "type", "min", "sec", "num", "size"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()
            
    if "name" in df.columns:
        df.loc[df["name"] == "", "name"] = "Коллеги"

    if "type" in df.columns:
        df["type"] = df["type"]
    else:
        df["type"] = "digital"

    if "mall" in df.columns:
        df["mall"] = normalize_mall_column(df["mall"], add_prefix=add_prefix)

    base_rim_required = {"rim", "num", "size"}
    if base_rim_required.issubset(df.columns):
        df["rim"] = df.apply(format_rim_entry, axis=1)

    contacts = []
    for idx, row in df.iterrows():
        parts = split_emails(row["email"])
        if not parts:
            raise ValueError(
                f"❌ Строка {idx + 2} не содержит email. Удалите её или заполните."
            )
        for e in parts:
            if not re.match(email_regex, e):
                raise ValueError(f"❌ Неверный формат email: {e} в строке {idx + 2}")
        primary = parts[0]
        cc = parts[1:]

        contact = {
            "email": primary,
            "name": row.get("name", ""),
            "mall": row.get("mall", ""),
            "city": row.get("city", ""),
            "rim": row.get("rim", ""),
            "_cc_emails": cc,
        }
        contacts.append(contact)

    df = pd.DataFrame(contacts)

    # Combine rows for the same recipient (email) so batching won't split parts
    # of a single recipient across different batches. We always group by email
    # and aggregate mall/rim information when present.
    if "email" in df.columns and not df.empty:
        combined_contacts = []
        for email, email_df in df.groupby("email", as_index=False):
            name = email_df["name"].iloc[0] if "name" in email_df.columns else ""
            city = email_df["city"].iloc[0] if "city" in email_df.columns else ""
            cc_emails = (
                email_df["_cc_emails"].iloc[0]
                if "_cc_emails" in email_df.columns
                else []
            )

            mall_combined = ""
            rim_combined = ""

            if "mall" in email_df.columns:
                mall_names_list = []
                mall_rims_pairs = [] 
                for mall_name, mall_df in email_df.groupby("mall", as_index=False):
                    mall_name_prefixed = normalize_mall_column(
                        pd.Series([mall_name]), add_prefix=add_prefix
                    ).iloc[0]

                    mall_names_list.append(mall_name_prefixed)

                    if "rim" in email_df.columns:
                        rims_text = "\n".join(mall_df["rim"].astype(str))
                        mall_rims_pairs.append((mall_name_prefixed, rims_text))

                # join mall names with commas and 'и' before the last; if two items use ' и '
                def join_mall_names(names):
                    names = [n for n in names if n]
                    if not names:
                        return ""
                    if add_prefix and len(names) > 1 and all(
                        name.casefold().startswith("тц ") for name in names
                    ):
                        names = [names[0]] + [name[3:] for name in names[1:]]
                    if len(names) == 1:
                        return names[0]
                    if len(names) == 2:
                        return f"{names[0]} и {names[1]}"
                    return ", ".join(names[:-1]) + f" и {names[-1]}"

                mall_combined = join_mall_names(mall_names_list)

                # build rim_combined: if multiple malls, number them and list rims per mall
                if len(mall_rims_pairs) > 1:
                    letters = "абвгдежзийклмнопрстуфхцчшщъыьэюя"

                    def letter_label(index):
                        label = ""
                        while index >= 0:
                            index, remainder = divmod(index, len(letters))
                            label = letters[remainder] + label
                            index -= 1
                        return label

                    numbered_sections = []
                    for i, (mname, rims_text) in enumerate(mall_rims_pairs, start=1):
                        numbered_rims = "\n".join(
                            f"{letter_label(j)}) {rim}"
                            for j, rim in enumerate(rims_text.splitlines())
                        )
                        section = f"{i}) {mname}:\n{numbered_rims}".strip()
                        numbered_sections.append(section)
                    rim_combined = "\n\n".join(numbered_sections)
                else:
                    # single mall: number the rims without numbering the mall
                    rims_text = mall_rims_pairs[0][1] if mall_rims_pairs else ""
                    rim_combined = "\n".join(
                        f"{i}) {rim}"
                        for i, rim in enumerate(rims_text.splitlines(), start=1)
                    )

            combined_contacts.append(
                {
                    "email": email,
                    "name": name,
                    "city": city,
                    "rim": rim_combined,
                    "mall": mall_combined,
                    "mall_count": len(mall_names_list)
                    if "mall" in email_df.columns
                    else 0,
                    "_cc_emails": cc_emails,
                }
            )

        df = pd.DataFrame(combined_contacts)

    if template_text:
        required_map = {"RIM": "rim", "LINK": "link", "MIN": "min", "SEC": "sec"}
        placeholders = set(re.findall(r"\$\{(\w+)\}", template_text))

        needed_columns = [required_map[p] for p in placeholders if p in required_map]
        missing_cols = [col for col in needed_columns if col not in df.columns]
        if missing_cols:
            raise ValueError(
                f"❌ Нет необходимого столбца(ов): {', '.join(missing_cols)}"
            )

        if "DOC" in placeholders and not (doc and str(doc).strip()):
            raise ValueError("❌ Нет необходимого поля doc (ссылка)")

    return df.to_dict(orient="records")


def read_template(template_path):
    with open(template_path, "r", encoding="utf-8") as file:
        return Template(file.read())


def send_batch(
    my_address,
    password,
    batch_contacts,
    cc_addresses,
    brand,
    period,
    doc,
    template_text,
    display_name,
):
    """Send messages and return primary-recipient outcomes plus temporary refusals."""
    return _send_recipient_attempts(
        [
            {
                "contact": contact,
                "recipients": list(dict.fromkeys(
                    [contact.get("email", "")]
                    + list(set(cc_addresses or []) | set(contact.get("_cc_emails", [])))
                )),
                "primary": contact.get("email", ""),
            }
            for contact in batch_contacts
        ],
        my_address,
        password,
        cc_addresses,
        brand,
        period,
        doc,
        template_text,
        display_name,
    )


def retry_refused_recipients(
    retry_items,
    my_address,
    password,
    cc_addresses,
    brand,
    period,
    doc,
    template_text,
    display_name,
):
    """Retry only the envelope recipients that were temporarily refused."""
    return _send_recipient_attempts(
        retry_items,
        my_address,
        password,
        cc_addresses,
        brand,
        period,
        doc,
        template_text,
        display_name,
    )


class SMTPBatchError(Exception):
    def __init__(self, message, partial_result):
        super().__init__(message)
        self.partial_result = partial_result


def _send_recipient_attempts(
    attempts,
    my_address,
    password,
    cc_addresses,
    brand,
    period,
    doc,
    template_text,
    display_name,
):
    template = Template(template_text)
    context = ssl.create_default_context()
    cc_addresses = cc_addresses or []

    if SMTP_PROTOCOL == "SSL":
        server_cm = smtplib.SMTP_SSL(
            SMTP_HOST, SMTP_PORT, context=context, timeout=SMTP_TIMEOUT
        )
    else:
        server_cm = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=SMTP_TIMEOUT)

    result = {"accepted_primary": [], "retry": [], "failed_primary": []}
    with server_cm as server:
        server.set_debuglevel(1)
        server.ehlo()
        if SMTP_PROTOCOL == "STARTTLS":
            server.starttls(context=context)
            server.ehlo()

        server.login(my_address, password)

        for attempt in attempts:
            contact = attempt["contact"]
            recipients = attempt["recipients"]
            msg = MIMEMultipart()
            mall_name = contact.get("mall", "").replace('"', "")

            message = template.safe_substitute(
                NAME=contact.get("name", ""),
                BRAND=brand,
                PERIOD=period,
                MALL=mall_name,
                RIM=contact.get("rim", ""),
                LINK=contact.get("link", ""),
                MIN=contact.get("min", ""),
                SEC=contact.get("sec", ""),
                DOC=doc or "",
            )

            contact_cc = contact.get("_cc_emails", [])
            all_cc = list(set(cc_addresses + contact_cc))

            msg["From"] = formataddr((display_name, my_address))
            msg["To"] = contact.get("email", "")
            if all_cc:
                msg["Cc"] = ", ".join(all_cc)
            # If multiple malls are combined for this contact, omit the city in subject
            mall_count = int(contact.get("mall_count", 1) or 1)
            if mall_count > 1:
                subject = f"{mall_name} // {brand} // {period}"
            else:
                subject = (
                    f"{mall_name} (г. {contact.get('city', '')}) // {brand} // {period}"
                )
            msg["Subject"] = subject
            msg.attach(MIMEText(message, "plain"))

            try:
                refused = server.send_message(
                    msg, from_addr=my_address, to_addrs=recipients
                )
            except smtplib.SMTPRecipientsRefused as error:
                refused = error.recipients
            except smtplib.SMTPResponseException as error:
                code = error.smtp_code
                response = error.smtp_error
                reason = response.decode("utf-8", errors="replace") if isinstance(response, bytes) else str(response)
                for recipient in recipients:
                    retry_item = {
                        "contact": contact,
                        "recipients": [recipient],
                        "primary": attempt.get("primary") if recipient == attempt.get("primary") else None,
                        "reason": f"SMTP {code}: {reason}",
                    }
                    if 400 <= code < 500:
                        result["retry"].append(retry_item)
                    elif recipient == attempt.get("primary"):
                        result["failed_primary"].append(
                            {"email": recipient, "reason": retry_item["reason"]}
                        )
                continue
            except Exception as error:
                raise SMTPBatchError(str(error), result) from error

            for recipient in recipients:
                refusal = refused.get(recipient)
                if refusal is None:
                    if recipient == attempt.get("primary"):
                        result["accepted_primary"].append(recipient)
                    continue
                code, response = refusal
                reason = response.decode("utf-8", errors="replace") if isinstance(response, bytes) else str(response)
                retry_item = {
                    "contact": contact,
                    "recipients": [recipient],
                    "primary": attempt.get("primary") if recipient == attempt.get("primary") else None,
                    "reason": f"SMTP {code}: {reason}",
                }
                if 400 <= code < 500:
                    result["retry"].append(retry_item)
                elif recipient == attempt.get("primary"):
                    result["failed_primary"].append(
                        {"email": recipient, "reason": f"SMTP {code}: {reason}"}
                    )
            del msg

    return result


def split_emails(email_str):
    s = str(email_str)
    for sep in [",", ";", "/", "|", " и "]:
        s = s.replace(sep, " ")
    parts = [p.strip() for p in s.split() if p.strip()]
    return parts


def pluralize(n, forms):

    n = abs(n) % 100
    n1 = n % 10

    if 10 < n < 20:
        return forms[2]
    if 1 < n1 < 5:
        return forms[1]
    if n1 == 1:
        return forms[0]
    return forms[2]
