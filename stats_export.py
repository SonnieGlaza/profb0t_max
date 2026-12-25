import os
import json
import asyncio
import logging
from datetime import datetime, timezone, timedelta

import psycopg2
import psycopg2.extras
import aiohttp

log = logging.getLogger("max_bot")

MAX_TOKEN = os.getenv("MAX_TOKEN", "")
DATABASE_URL = os.getenv("DATABASE_URL", "")
BASE_URL = "https://platform-api2.max.ru"

SAMARA_TZ = timezone(timedelta(hours=4))

TEST_NAMES = {
    "klimov_self": "ДДО",
    "yovashi": "Йовайши (проф. склонности, модиф. Резапкиной)",
    "holland": "Голланд (RIASEC, пары профессий)",
    "kettell": "Кеттелл 16PF",
    "kettell_c": "Кеттелл 16PF/C (подр.)",
    "kot": "КОТ (краткий ориентировочный тест)",
    "en57": "ЭН - 57",
    "en60": "ЭН - 60 (подр.)",
    "opg": "ОПГ (опросник профессиональной готовности)",
    "prof_table": "Таблица для ориентировочного определения предпочтительности типа будущей профессии",
}

KLIMOV_NAMES = [
    ("Ч", "Человек — человек"),
    ("З", "Человек — знаковая система"),
    ("Х", "Человек — художественный образ"),
    ("Т", "Человек — техника"),
    ("П", "Человек — природа"),
]

ANKETA_HEADERS = [
    ("user_id", "ID пользователя"), ("fio", "ФИО"), ("institution", "Учебное заведение"),
    ("specialty", "Специальность"), ("study_group", "Учебная группа"), ("course", "Курс"),
    ("education_level", "Уровень образования"),
    ("form_of_study", "Форма обучения"), ("contacts", "Контакты"),
    ("employment_status", "Статус занятости"), ("target_contract", "Целевой договор"),
    ("experience", "Опыт работы"), ("practice_eval", "Оценка практик"),
    ("events", "Участие в мероприятиях"), ("resume_status", "Наличие резюме"),
    ("interview_training", "Тренинги по собеседованию"), ("special_status", "Особый статус"),
    ("military", "Призыв на военную службу"), ("maternity", "Отпуск по уходу за ребёнком"),
    ("graduate", "Выпускной курс"), ("post_plans", "Планы после выпуска"),
    ("help_needed", "Нужная помощь"),
    ("consent_status", "Согласие на обработку ПД"), ("created_at", "Дата заполнения"),
]


def _link(user_id):
    uid = int(user_id)
    if uid >= 0:
        return f"max.ru/user/{uid}"
    return f"vk.com/id{abs(uid)}"


def _consent_text(p):
    if not p:
        return "Нет подтверждения"
    if str(p.get("consent_status") or "") != "accepted":
        return "Нет подтверждения"
    parts = []
    at = p.get("consent_at")
    exp = p.get("consent_expires_at")
    if at:
        parts.append(datetime.fromtimestamp(int(at), timezone.utc).strftime("%Y-%m-%d %H:%M UTC"))
        if exp:
            parts.append("действует до " + datetime.fromtimestamp(int(exp), timezone.utc).strftime("%Y-%m-%d %H:%M UTC"))
    ver = p.get("consent_version")
    if ver:
        parts.append("версия " + ver)
    if parts:
        return "Да — " + "; ".join(parts)
    return "Да"


def _summary_text(row):
    text = row.get("final_scores_json") or ""
    if not text:
        return ""
    try:
        data = json.loads(text)
    except Exception:
        return text
    if isinstance(data, dict) and "summary" in data:
        return str(data.get("summary") or "")
    if isinstance(data, dict) and any(k in data for k in ("П", "Т", "З", "Х", "Ч")) and row.get("test_id") == "klimov_self":
        pairs = [(code, data.get(code, 0)) for code, _ in KLIMOV_NAMES]
        pairs.sort(key=lambda x: -x[1])
        names = dict(KLIMOV_NAMES)
        lines = ["ДДО (Климов): топ-3 столбца по сумме баллов:"]
        for i, (code, val) in enumerate(pairs[:3], start=1):
            lines.append(f"{i}. {names[code]} — {val}")
        lines.append("")
        lines.append("Все столбцы:")
        for code, val in pairs:
            lines.append(f"• {names[code]}: {val}")
        return "\n".join(lines)
    return json.dumps(data, ensure_ascii=False)


def _status_text(status):
    if status == "completed":
        return "Да"
    if status == "aborted":
        return "Нет — прервано"
    return "Нет"


def build_stats_xlsx():
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment

    conn = psycopg2.connect(DATABASE_URL)
    cur = conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)

    cur.execute("SELECT * FROM user_profiles")
    profiles = {int(r["user_id"]): r for r in cur.fetchall()}

    cur.execute("SELECT * FROM test_sessions ORDER BY user_id, started_at, id")
    sessions = cur.fetchall()

    cur.execute(
        "SELECT a.*, s.started_at AS sess_started, s.test_id AS sess_test "
        "FROM answer_log a JOIN test_sessions s ON s.id = a.session_id "
        "ORDER BY a.session_id, a.step_index"
    )
    answers = cur.fetchall()

    cur.execute("SELECT * FROM answers ORDER BY created_at NULLS LAST, user_id")
    anketas = cur.fetchall()
    conn.close()

    wb = Workbook()
    bold = Font(bold=True)

    def style_header(ws, headers):
        for i, h in enumerate(headers, start=1):
            c = ws.cell(row=1, column=i, value=h)
            c.font = bold
            c.alignment = Alignment(horizontal="center")

    ws = wb.active
    ws.title = "сводка"
    headers = ["№ (новый пользователь — новый номер)", "Ссылка на пользователя", "Имя аккаунта / ФИО",
               "Населённый пункт", "Согласие на обработку ПДн", "Название теста", "Завершил",
               "Дата и время", "Итоги теста"]
    style_header(ws, headers)

    user_nums = {}
    next_num = 1
    for s in sessions:
        uid = int(s["user_id"])
        if uid not in user_nums:
            user_nums[uid] = next_num
            next_num += 1
    for a in anketas:
        uid = int(a["user_id"])
        if uid not in user_nums:
            user_nums[uid] = next_num
            next_num += 1

    r_idx = 2
    for s in sessions:
        uid = int(s["user_id"])
        p = profiles.get(uid, {})
        when = ""
        if s.get("started_at"):
            when = datetime.fromtimestamp(int(s["started_at"]), SAMARA_TZ).strftime("%Y-%m-%d %H:%M:%S")
        vals = [
            user_nums[uid], _link(uid), p.get("full_name") or "", p.get("locality") or "",
            _consent_text(p), TEST_NAMES.get(s["test_id"], s["test_id"]), _status_text(s["status"]),
            when, _summary_text(s),
        ]
        for i, v in enumerate(vals, start=1):
            ws.cell(row=r_idx, column=i, value=v)
        r_idx += 1

    for i, w in enumerate([14, 26, 30, 18, 40, 40, 16, 20, 80], start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    ws2 = wb.create_sheet("ответы")
    headers2 = ["№ (новый пользователь — новый номер)", "Ссылка на пользователя", "Имя аккаунта / ФИО",
                "Населённый пункт", "Согласие на обработку ПДн", "Название теста", "Вопрос", "Ответ", "Результат"]
    style_header(ws2, headers2)
    for idx, a in enumerate(answers, start=2):
        uid = int(a["user_id"])
        p = profiles.get(uid, {})
        try:
            w = json.loads(a.get("weights_json") or "{}")
            res = ", ".join(f"{k}: {v}" for k, v in w.items()) if isinstance(w, dict) else ""
        except Exception:
            res = ""
        vals = [
            user_nums.get(uid, ""), _link(uid), p.get("full_name") or "", p.get("locality") or "",
            _consent_text(p), TEST_NAMES.get(a["test_id"], a["test_id"]),
            a.get("question_text") or "", a.get("answer_label") or "", res,
        ]
        for i, v in enumerate(vals, start=1):
            ws2.cell(row=idx, column=i, value=v)
    for i, w in enumerate([14, 26, 30, 18, 40, 40, 80, 40, 20], start=1):
        ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = w

    ws3 = wb.create_sheet("анкеты")
    style_header(ws3, [h for _, h in ANKETA_HEADERS])
    for idx, a in enumerate(anketas, start=2):
        for i, (key, _) in enumerate(ANKETA_HEADERS, start=1):
            val = a.get(key)
            if key == "created_at" and val is not None:
                val = val.strftime("%Y-%m-%d %H:%M")
            ws3.cell(row=idx, column=i, value=val if val is not None else "")
    for i, (key, h) in enumerate(ANKETA_HEADERS, start=1):
        ws3.column_dimensions[ws3.cell(row=1, column=i).column_letter].width = min(max(len(h) + 2, 14), 40)

    fname = "stats_export_max.xlsx"
    wb.save(fname)
    counts = {"summary": len(sessions), "answers": len(answers), "anketas": len(anketas), "users": len(user_nums)}
    return fname, counts


def _upload_ssl_context():
    import ssl
    import certifi
    ctx = ssl.create_default_context(cafile=certifi.where())
    base = os.path.dirname(os.path.abspath(__file__))
    for pth in (os.path.join(base, "full_certs.pem"), "full_certs.pem", "/app/full_certs.pem"):
        if os.path.exists(pth):
            try:
                ctx.load_verify_locations(cafile=pth)
            except Exception:
                pass
            break
    return ctx


async def api_upload_file(session, file_path, filename):
    headers = {"Authorization": MAX_TOKEN}
    async with session.post(f"{BASE_URL}/uploads", params={"type": "file"}, headers=headers) as resp:
        meta_text = await resp.text()
        log.info("POST /uploads -> %s: %s", resp.status, meta_text[:300])
        try:
            meta = json.loads(meta_text)
        except Exception:
            raise Exception(f"POST /uploads -> {resp.status}: {meta_text[:200]}")
    upload_url = meta.get("url")
    if not upload_url:
        raise Exception(f"Не получен url для загрузки: {meta}")
    with open(file_path, "rb") as f:
        data = aiohttp.FormData()
        data.add_field("data", f, filename=filename)
        connector = aiohttp.TCPConnector(ssl=_upload_ssl_context())
        async with aiohttp.ClientSession(connector=connector) as up_session:
            async with up_session.post(upload_url, data=data) as up_resp:
                up_text = await up_resp.text()
                log.info("Upload file -> %s: %s", up_resp.status, up_text[:300])
                try:
                    result = json.loads(up_text)
                except Exception:
                    result = {}
    token = result.get("token") or meta.get("token")
    if token:
        return {"token": token}
    return result


async def api_send_message(session, chat_id, text, attachments=None, user_id=None):
    params = {"user_id": user_id} if user_id else {"chat_id": chat_id}
    headers = {"Authorization": MAX_TOKEN, "Content-Type": "application/json"}
    body = {"text": text}
    if attachments:
        body["attachments"] = attachments
    last = ""
    for attempt in range(8):
        async with session.post(f"{BASE_URL}/messages", params=params, headers=headers, json=body) as resp:
            resp_text = await resp.text()
            if resp.status == 200:
                return
            last = f"{resp.status}: {resp_text[:200]}"
            if attachments and "attachment.not.ready" in resp_text:
                await asyncio.sleep(2 + attempt * 2)
                continue
            break
    log.error("POST /messages -> %s", last)
    raise Exception(last)


async def send_stats(session, chat_id, user_id=None):
    fname = None
    try:
        fname, counts = build_stats_xlsx()
        if not (counts["summary"] or counts["answers"] or counts["anketas"]):
            await api_send_message(session, chat_id, "Пока нет данных для выгрузки.", user_id=user_id)
            return
        file_title = "Статистика и анкеты.xlsx"
        result = await api_upload_file(session, fname, file_title)
        if "token" not in result:
            raise Exception(f"Нет token в ответе: {result}")
        attachments = [{"type": "file", "payload": {"token": result["token"]}}]
        msg = (
            "📊 Выгрузка в xlsx:\n"
            f"• Лист «сводка» — {counts['summary']} прохождений тестов\n"
            f"• Лист «ответы» — {counts['answers']} ответов на вопросы\n"
            f"• Лист «анкеты» — {counts['anketas']} анкет\n\n"
            f"Всего пользователей: {counts['users']}"
        )
        await api_send_message(session, chat_id, msg, attachments, user_id)
    except Exception as e:
        log.error("Ошибка выгрузки /stats: %s", e, exc_info=True)
        await api_send_message(session, chat_id, f"Не удалось выгрузить статистику: {e}", user_id=user_id)
    finally:
        if fname and os.path.exists(fname):
            os.remove(fname)
