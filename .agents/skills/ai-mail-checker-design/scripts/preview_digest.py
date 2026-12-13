"""Render sample AI Digest HTML previews without calling Outlook or AI APIs."""
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[4]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.outlook import build_digest_email


SAMPLE_ANALYSIS = {
    "overall_summary": (
        "Є 1 критичний запит від клієнта щодо підписання додаткової угоди до 18:00, "
        "1 робоче питання по релізу та 2 неоплачені рахунки (хмарний хостинг і бухгалтерський супровід). "
        "Ще 2 листи вже опрацьовано або носять інформаційний характер."
    ),
    "urgent": [
        {
            "email_index": 1,
            "mailbox": "director@company.ua",
            "sender": "Олена Коваленко <o.kovalenko@client-group.ua>",
            "subject": "ТЕРМІНОВО: Погодження додаткової угоди №14 до 18:00 сьогодні",
            "received": "10.12.2026 14:22",
            "reply_status": "Без відповіді",
            "summary": "Клієнт надіслав фінальну редакцію додаткової угоди №14 з оновленим графіком поставок — потрібно перевірити п. 3.2 та підписати у «Вчасно» до 18:00, інакше відвантаження перенесеться на наступний тиждень.",
            "attachments": ["Dodatkova_ugoda_14_final.pdf", "Specyfikaciya_Q4.xlsx"],
            "open_url": "aimail://open/demo00000001",
        }
    ],
    "important": [
        {
            "email_index": 2,
            "mailbox": "director@company.ua",
            "sender": "Максим Бондар <m.bondar@company.ua>",
            "subject": "План міграції сервера 1С на вихідних",
            "received": "10.12.2026 11:05",
            "reply_status": "Без відповіді",
            "summary": "ІТ-команда готова перенести базу в суботу з 07:00 до 10:00 — просять підтвердити це вікно простою для бухгалтерії.",
            "open_url": "aimail://open/demo00000002",
        },
        {
            "email_index": 3,
            "mailbox": "finance@company.ua",
            "sender": "Ірина Савченко <i.savchenko@audit-pro.ua>",
            "subject": "Уточнення акту звірки за листопад 2026",
            "received": "10.12.2026 10:40",
            "reply_status": "Без відповіді",
            "summary": "Виявлено розбіжність на 4 200 грн по акту №88 — аудитор просить надіслати скан-копію підписаного акту до п'ятниці.",
            "attachments": ["Akt_zvirky_11_2026.pdf"],
            "open_url": "aimail://open/demo00000003",
        },
    ],
    "fyi": [
        {
            "email_index": 4,
            "mailbox": "director@company.ua",
            "sender": "Сергій Мельник <s.melnyk@partner.ua>",
            "subject": "RE: Комерційна пропозиція на 2027 рік",
            "received": "10.12.2026 09:50",
            "reply_status": "Є відповідь (10.12.2026 10:15)",
            "summary": "Підтвердили отримання оновленого прайсу, зустріч узгоджено на понеділок.",
            "open_url": "aimail://open/demo00000004",
        },
        {
            "email_index": 5,
            "mailbox": "finance@company.ua",
            "sender": "ПриватБанк Бізнес",
            "subject": "Виписка по рахунку за 07.12.2026",
            "received": "08.12.2026 08:12",
            "reply_status": "Переслано (10.12.2026 08:30)",
            "summary": "Щоденна банківська виписка автоматично переслана головному бухгалтеру.",
            "open_url": "aimail://open/demo00000005",
        },
    ],
    "invoices": [
        {
            "email_index": 6,
            "mailbox": "finance@company.ua",
            "sender": "CloudUkraine Billing <billing@cloudukraine.ua>",
            "subject": "Рахунок №INV-2026-4419 за хмарну інфраструктуру (грудень)",
            "received": "10.12.2026 09:15",
            "reply_status": "Без відповіді",
            "amount": "18 450,00 грн",
            "due_date": "15.12.2026",
            "summary": "Щомісячний рахунок за оренду серверів і бекапи за грудень 2026 — погодити та передати в оплату.",
            "attachments": ["INV-2026-4419.pdf", "Act_4419.pdf"],
            "open_url": "aimail://open/demo00000006",
        },
        {
            "email_index": 7,
            "mailbox": "director@company.ua",
            "sender": "Microsoft 365 Partner <orders@softline.ua>",
            "subject": "Invoice #SL-9082 — Microsoft 365 Business Premium (12 ліцензій)",
            "received": "10.12.2026 08:45",
            "reply_status": "Без відповіді",
            "amount": "264,00 USD",
            "due_date": "18.12.2026",
            "summary": "Продовження підписки Microsoft 365 Business Premium для 12 співробітників — перевірити кількість ліцензій і сплатити.",
            "attachments": ["Invoice_SL-9082.pdf"],
            "open_url": "aimail://open/demo00000007",
        },
    ],
    "skipped_count": 19,
}

SAMPLE_STATS = {
    "stores_checked": 2,
    "store_names": ["director@company.ua", "finance@company.ua"],
    "per_store_counts": {"director@company.ua": 16, "finance@company.ua": 10},
    "collected": 26,
    "skipped_bulk": 9,
    "skipped_sender": 4,
}


def main() -> None:
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "logs"
    out_dir.mkdir(parents=True, exist_ok=True)

    subj_multi, html_multi = build_digest_email(
        SAMPLE_ANALYSIS, SAMPLE_STATS, "gemini / gemini-3.5-flash-lite", 24
    )
    multi_path = out_dir / "preview_digest_multi.html"
    multi_path.write_text(html_multi, encoding="utf-8")

    single_stats = dict(SAMPLE_STATS, stores_checked=1, store_names=["director@company.ua"])
    subj_single, html_single = build_digest_email(
        SAMPLE_ANALYSIS, single_stats, "gemini / gemini-3.5-flash-lite", 24, mailbox_label="director@company.ua"
    )
    single_path = out_dir / "preview_digest_single.html"
    single_path.write_text(html_single, encoding="utf-8")

    print(f"Multi-mailbox subject : {subj_multi}")
    print(f"Saved multi preview   : {multi_path}")
    print(f"Single-mailbox subject: {subj_single}")
    print(f"Saved single preview  : {single_path}")


if __name__ == "__main__":
    main()
