# app/email_worker.py
import math
import logging
import os
import smtplib
import socket
import time
from datetime import datetime
from email.message import EmailMessage

from dotenv import load_dotenv

load_dotenv()

from app.email_sender import (
    SMTPBatchError,
    pluralize,
    send_email,
    smtp_connection,
)
from app.job_store import (
    claim_next_job,
    finish_job,
    get_job_recipients,
    get_job_report_snapshot,
    get_interrupted_jobs,
    mark_recipients_sending,
    open_secret,
    update_recipient_statuses,
    update_job,
)

MAX_TEMPORARY_RETRIES = 3
TEMPORARY_RETRY_DELAY_SECONDS = 10
CRASH_REPORT_ATTEMPTS = 3
CRASH_REPORT_RETRY_DELAY_SECONDS = 2
STALE_JOB_TIMEOUT_SECONDS = int(os.environ.get("STALE_JOB_TIMEOUT_SECONDS", "1800"))
INTERRUPTED_JOB_MESSAGE = "Задача прервана перезапуском фонового обработчика."


def build_crash_report(job_id, created_at, recipients):
    job_time = datetime.fromtimestamp(created_at).astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")
    lines = [
        f"Job ID: {job_id}",
        f"Job time: {job_time}",
        "",
        f"{'Recipient':<40} | {'Status':<20} | {'Attempts':<8} | Reason",
        f"{'-' * 40}-+-{'-' * 20}-+-{'-' * 8}-+-{'-' * 40}",
    ]
    for recipient in recipients:
        status = recipient["status"]
        if status in {"sending", "unknown"}:
            status = f"{status} (delivery uncertain)"
        reason = recipient.get("last_error") or ""
        lines.append(
            f"{recipient['email']:<40} | {status:<20} | {recipient['attempts']:<8} | {reason}"
        )
    return job_time, "\n".join(lines)


def send_crash_report(job_id, data, created_at, recipients):
    sender = data.get("my_address")
    encrypted_password = data.get("password")
    if not sender or not encrypted_password:
        logging.error("Crash report skipped for job %s: sender credentials are missing", job_id)
        return False

    job_time, body = build_crash_report(job_id, created_at, recipients)
    message = EmailMessage()
    message["From"] = sender
    message["To"] = sender
    message["Subject"] = f"CRASH REPORT from Dooh Email Sender {job_time}"
    message.set_content(body)

    for attempt in range(1, CRASH_REPORT_ATTEMPTS + 1):
        try:
            with smtp_connection(sender, open_secret(encrypted_password)) as server:
                server.send_message(message, from_addr=sender, to_addrs=[sender])
            logging.info("Crash report sent for job %s", job_id)
            return True
        except Exception:
            logging.exception(
                "Crash report attempt %s/%s failed for job %s",
                attempt,
                CRASH_REPORT_ATTEMPTS,
                job_id,
            )
            if attempt < CRASH_REPORT_ATTEMPTS:
                time.sleep(CRASH_REPORT_RETRY_DELAY_SECONDS)
    return False


def report_and_finalize_interrupted_job(snapshot):
    job_id = snapshot["id"]
    try:
        send_crash_report(
            job_id,
            snapshot["data"],
            snapshot["created_at"],
            snapshot["recipients"],
        )
    finally:
        finish_job(
            job_id,
            state="error",
            message=INTERRUPTED_JOB_MESSAGE,
            error="Worker restarted while job was processing",
            sent=snapshot["sent"],
            batch=snapshot["batch"],
            total=snapshot["total"],
        )


def report_stale_jobs():
    for snapshot in get_interrupted_jobs(STALE_JOB_TIMEOUT_SECONDS):
        report_and_finalize_interrupted_job(snapshot)


def report_and_finalize_failed_job(job_id, data, error, *, sent, batch, total, failed):
    try:
        snapshot = get_job_report_snapshot(job_id)
        send_crash_report(
            job_id,
            data,
            snapshot["created_at"] if snapshot else time.time(),
            snapshot["recipients"] if snapshot else [],
        )
    finally:
        finish_job(
            job_id,
            state="error",
            message=error["message"],
            error=error["detail"],
            sent=sent,
            batch=batch,
            total=total,
            failed_recipients=failed,
        )


def describe_job_error(error):
    cause = error.__cause__ if isinstance(error, SMTPBatchError) else error

    if isinstance(cause, smtplib.SMTPAuthenticationError):
        return (
            "Ошибка входа на SMTP-сервер почты: яндекс отклонил авторизацию. "
            "Проверьте адрес отправителя и пароль приложения, а также разрешён ли SMTP-доступ."
        )
    if isinstance(cause, ValueError):
        return f"Не удалось подготовить данные писем: {cause}"
    if isinstance(
        cause,
        (
            smtplib.SMTPNotSupportedError,
            smtplib.SMTPConnectError,
            smtplib.SMTPServerDisconnected,
            smtplib.SMTPResponseException,
            socket.gaierror,
            TimeoutError,
            socket.timeout,
            ConnectionRefusedError,
            OSError,
        ),
    ):
        return f"Яндекс не отвечает, попробуйте проверить вашу сеть и впн и повторите отправку. Ошибка: {cause}"
    return f"Непредвиденная ошибка при обработке задачи: {cause}"


def process_job(job_id, data):
    accepted_primary = set()
    failed_primary = {}
    retry_items = []
    contacts = []
    sending_primary = set()
    batch_number = 0
    total_batches = 0
    try:
        if data.get("contacts_error"):
            message = f"❌ Файл контактов не удалось обработать, письма не отправлялись. Проверьте файл, ошибка: {data['contacts_error']}"
            finish_job(
                job_id,
                state="error",
                message=message,
                error=data["contacts_error"],
                sent=0,
                batch=0,
                total=0,
                failed_recipients=[],
            )
            return

        contacts = get_job_recipients(job_id)
        total_batches = math.ceil(len(contacts) / data["batch_size"]) if contacts else 0
        update_job(job_id, message="Подготовка писем.", total=total_batches)

        for batch_number in range(total_batches):
            start = batch_number * data["batch_size"]
            batch_contacts = contacts[start : start + data["batch_size"]]
            with smtp_connection(
                data["my_address"], open_secret(data["password"])
            ) as server:
                for contact in batch_contacts:
                    primary = contact.get("email", "")
                    mark_recipients_sending(job_id, [primary])
                    sending_primary.add(primary)
                    result = send_email(
                        server,
                        contact,
                        data["my_address"],
                        data["cc_addresses"],
                        data["brand"],
                        data["period"],
                        data["doc"],
                        data["template_text"],
                        data["display_name"],
                    )
                    accepted_primary.update(result["accepted_primary"])
                    retry_items.extend(result["retry"])
                    failed_primary.update(
                        (item["email"], item)
                        for item in result["failed_primary"]
                    )
                    update_recipient_statuses(
                        job_id,
                        sent=result["accepted_primary"],
                        failed=result["failed_primary"],
                        retrying=[
                            item["primary"]
                            for item in result["retry"]
                            if item.get("primary")
                        ],
                    )
                    sending_primary.discard(primary)
            update_job(
                job_id,
                message=f"Отправлено {batch_number + 1}/{total_batches} партий. Через таймаут отправка продолжится.",
                sent=len(accepted_primary),
                batch=batch_number + 1,
                total=total_batches,
            )
            if batch_number + 1 < total_batches:
                time.sleep(data["pause_seconds"])

        for retry_round in range(1, MAX_TEMPORARY_RETRIES + 1):
            if not retry_items:
                break
            update_job(
                job_id,
                message=f"Повторная отправка временно отклонённых адресов: попытка {retry_round}/{MAX_TEMPORARY_RETRIES}.",
                sent=len(accepted_primary),
            )
            time.sleep(TEMPORARY_RETRY_DELAY_SECONDS)
            next_retry_items = []
            with smtp_connection(
                data["my_address"], open_secret(data["password"])
            ) as server:
                for retry_item in retry_items:
                    primary = retry_item.get("primary")
                    if primary:
                        mark_recipients_sending(job_id, [primary])
                        sending_primary.add(primary)
                    result = send_email(
                        server,
                        retry_item["contact"],
                        data["my_address"],
                        data["cc_addresses"],
                        data["brand"],
                        data["period"],
                        data["doc"],
                        data["template_text"],
                        data["display_name"],
                        recipients=retry_item["recipients"],
                        primary=primary,
                    )
                    accepted_primary.update(result["accepted_primary"])
                    next_retry_items.extend(result["retry"])
                    failed_primary.update(
                        (item["email"], item)
                        for item in result["failed_primary"]
                    )
                    update_recipient_statuses(
                        job_id,
                        sent=result["accepted_primary"],
                        failed=result["failed_primary"],
                        retrying=[
                            item["primary"]
                            for item in result["retry"]
                            if item.get("primary")
                        ],
                    )
                    if primary:
                        sending_primary.discard(primary)
            retry_items = next_retry_items

        for item in retry_items:
            primary = item.get("primary")
            if primary:
                failed_primary[primary] = {
                    "email": primary,
                    "reason": item.get("reason", "Temporary SMTP error even after maximum retries"),
                }

        primary_recipients = {contact["email"] for contact in contacts}
        accepted_primary.intersection_update(primary_recipients)
        for address in primary_recipients - accepted_primary:
            failed_primary.setdefault(address, {"email": address, "reason": "Not accepted by SMTP"})
        failed_list = [failed_primary[address] for address in sorted(failed_primary)]
        update_recipient_statuses(job_id, failed=failed_list)
        sent_count = len(accepted_primary)
        failed_count = len(primary_recipients - accepted_primary)
        sent_word = pluralize(sent_count, ("письмо", "письма", "писем"))
        failed_word = pluralize(failed_count, ("письмо", "письма", "писем"))
        summary = f"Отправлено успешно {sent_count} {sent_word}"
        if failed_list:
            summary += f", неуспешно {failed_count} {failed_word}. Не отправлены: " + ", ".join(item["email"] for item in failed_list)
        finish_job(
            job_id,
            state="completed",
            message=summary,
            sent=sent_count,
            batch=batch_number + 1 if total_batches else 0,
            total=total_batches,
            failed_recipients=failed_list,
        )
    except Exception as error:
        if isinstance(error, SMTPBatchError):
            partial_result = error.partial_result
            accepted_primary.update(partial_result["accepted_primary"])
            retry_items.extend(partial_result["retry"])
            failed_primary.update(
                (item["email"], item)
                for item in partial_result["failed_primary"]
            )
            update_recipient_statuses(
                job_id,
                sent=partial_result["accepted_primary"],
                failed=partial_result["failed_primary"],
                retrying=[
                    item["primary"]
                    for item in partial_result["retry"]
                    if item.get("primary")
                ],
            )
        primary_recipients = {contact["email"] for contact in contacts}
        error_message = describe_job_error(error)
        if not contacts:
            message = f"❌ Файл контактов не удалось обработать, письма не отправлялись. Проверьте файл, ошибка: {error_message}"
            finish_job(
                job_id,
                state="error",
                message=message,
                error=error_message,
                sent=0,
                batch=batch_number,
                total=total_batches,
                failed_recipients=[],
            )
            return

        confirmed_failures = dict(failed_primary)
        for address in primary_recipients - accepted_primary:
            failed_primary.setdefault(
                address,
                {
                    "email": address,
                    "reason": "Delivery not confirmed because the job stopped unexpectedly",
                },
            )
        failed_list = [failed_primary[address] for address in sorted(failed_primary)]
        retrying_primary = {
            item.get("primary") for item in retry_items if item.get("primary")
        }
        update_recipient_statuses(
            job_id,
            sent=accepted_primary,
            failed=list(confirmed_failures.values()),
            retrying=retrying_primary,
            unknown=[
                address
                for address in sending_primary
                - accepted_primary
                - set(confirmed_failures)
                - retrying_primary
            ],
        )
        unknown_count = len(primary_recipients - accepted_primary)
        unknown_word = pluralize(unknown_count, ("адресат", "адресата", "адресатов"))
        message = (
            f"❌ Задача прервалась и статус не подтверждён для {unknown_count} {unknown_word}: "
            + ", ".join(item["email"] for item in failed_list)+ " Проверьте вручную!"
            + f" Ошибка: {error_message}. SMTP принял {len(accepted_primary)} адресов; "
        )
        report_and_finalize_failed_job(
            job_id,
            data,
            {"message": message, "detail": error_message},
            sent=len(accepted_primary),
            batch=batch_number,
            total=total_batches,
            failed=failed_list,
        )


def main():
    report_stale_jobs()
    print("Email worker started; waiting for jobs.", flush=True)
    while True:
        job = claim_next_job()
        if job is None:
            report_stale_jobs()
            time.sleep(2)
            continue
        job_id, data = job
        print(f"Processing email job {job_id}.", flush=True)
        process_job(job_id, data)


if __name__ == "__main__":
    main()