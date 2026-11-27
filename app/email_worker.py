import math
import os
import smtplib
import socket
import time

from dotenv import load_dotenv

load_dotenv()

from app.email_sender import (
    SMTPBatchError,
    get_contacts_from_excel,
    pluralize,
    retry_refused_recipients,
    send_batch,
)
from app.job_store import (
    claim_next_job,
    finish_job,
    mark_interrupted_jobs,
    open_secret,
    update_job,
)

MAX_TEMPORARY_RETRIES = 3
TEMPORARY_RETRY_DELAY_SECONDS = 10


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
    file_path = data["file_path"]
    accepted_primary = set()
    failed_primary = {}
    retry_items = []
    contacts = []
    batch_number = 0
    total_batches = 0
    try:
        contacts = get_contacts_from_excel(
            file_path,
            template_text=data["template_text"],
            doc=data["doc"],
            add_prefix=data["add_prefix"],
        )
        total_batches = math.ceil(len(contacts) / data["batch_size"]) if contacts else 0
        update_job(job_id, message="Подготовка писем.", total=total_batches)

        for batch_number in range(total_batches):
            start = batch_number * data["batch_size"]
            batch_contacts = contacts[start : start + data["batch_size"]]
            batch_result = send_batch(
                my_address=data["my_address"],
                password=open_secret(data["password"]),
                batch_contacts=batch_contacts,
                cc_addresses=data["cc_addresses"],
                brand=data["brand"],
                period=data["period"],
                doc=data["doc"],
                template_text=data["template_text"],
                display_name=data["display_name"],
            )
            accepted_primary.update(batch_result["accepted_primary"])
            retry_items.extend(batch_result["retry"])
            failed_primary.update(
                (item["email"], item) for item in batch_result["failed_primary"]
            )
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
            result = retry_refused_recipients(
                retry_items,
                my_address=data["my_address"],
                password=open_secret(data["password"]),
                cc_addresses=data["cc_addresses"],
                brand=data["brand"],
                period=data["period"],
                doc=data["doc"],
                template_text=data["template_text"],
                display_name=data["display_name"],
            )
            accepted_primary.update(result["accepted_primary"])
            retry_items = result["retry"]
            failed_primary.update(
                (item["email"], item) for item in result["failed_primary"]
            )

        for item in retry_items:
            primary = item.get("primary")
            if primary:
                failed_primary[primary] = {
                    "email": primary,
                    "reason": item.get("reason", "Temporary SMTP error after maximum retries"),
                }

        primary_recipients = {contact["email"] for contact in contacts}
        accepted_primary.intersection_update(primary_recipients)
        for address in primary_recipients - accepted_primary:
            failed_primary.setdefault(address, {"email": address, "reason": "Not accepted by SMTP"})
        failed_list = [failed_primary[address] for address in sorted(failed_primary)]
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

        for address in primary_recipients - accepted_primary:
            failed_primary.setdefault(
                address,
                {
                    "email": address,
                    "reason": "Delivery not confirmed because the job stopped unexpectedly",
                },
            )
        failed_list = [failed_primary[address] for address in sorted(failed_primary)]
        unknown_count = len(primary_recipients - accepted_primary)
        unknown_word = pluralize(unknown_count, ("адресат", "адресата", "адресатов"))
        message = (
            f"❌ Задача прервалась и статус не подтверждён для {unknown_count} {unknown_word}: "
            + ", ".join(item["email"] for item in failed_list)+ " Проверьте вручную!"
            + f" Ошибка: {error_message}. SMTP принял {len(accepted_primary)} адресов; "
        )
        finish_job(
            job_id,
            state="error",
            message=message,
            error=error_message,
            sent=len(accepted_primary),
            batch=batch_number,
            total=total_batches,
            failed_recipients=failed_list,
        )
    finally:
        try:
            os.remove(file_path)
        except FileNotFoundError:
            pass


def main():
    mark_interrupted_jobs()
    print("Email worker started; waiting for jobs.", flush=True)
    while True:
        job = claim_next_job()
        if job is None:
            time.sleep(1)
            continue
        job_id, data = job
        print(f"Processing email job {job_id}.", flush=True)
        process_job(job_id, data)


if __name__ == "__main__":
    main()