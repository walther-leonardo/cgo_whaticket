"""Export Whaticket agent performance from read-only API endpoints."""

from __future__ import annotations

import argparse
import logging
import os
import time
import unicodedata
from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from tempfile import NamedTemporaryFile
from zoneinfo import ZoneInfo

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


ROOT = Path(__file__).resolve().parent
API = "https://api.whaticket.com/api/v1"
LIMA = ZoneInfo("America/Lima")
NAMES = ("Brenda", "Rocio", "Yesika")
HEADERS = {
    "Agentes_dia": ["Fecha", "Mes", "Agente", "userId", "Conversaciones_participadas", "Iniciadas_en_cohorte", "Resueltas_en_cohorte", "Sin_respuesta_al_corte", "En_curso_al_corte", "Primera_respuesta_agente_seg", "Atencion_agente_seg", "Primera_respuesta_cohorte_seg", "Encuestas_enviadas", "Encuestas_respondidas", "CSAT_promedio_1a5"],
    "Agentes_mes": ["Desde", "Hasta", "Mes", "Agente", "userId", "Conversaciones_participadas", "Iniciadas_en_cohorte", "Resueltas_en_cohorte", "Sin_respuesta_al_corte", "En_curso_al_corte", "Primera_respuesta_agente_seg", "Atencion_agente_seg", "Primera_respuesta_cohorte_seg", "Encuestas_enviadas", "Encuestas_respondidas", "CSAT_promedio_1a5"],
    "Mensajes": ["Fecha_Lima", "Mes", "messageId", "chatId", "Agente", "userId", "Accion", "Tipo_medio", "Min_espera_bloque_cliente", "Mensajes_cliente_en_bloque"],
    "Acciones_dia": ["Fecha", "Mes", "Agente", "userId", "Respuestas", "Notas_internas", "Chats_con_accion", "Respuestas_a_bloque", "Espera_media_min", "Espera_mediana_min"],
    "Chats_acciones": ["chatId", "Agente", "userId", "Primer_accion_Lima", "Ultima_accion_Lima", "Respuestas", "Notas_internas"],
    "Cobertura": ["Fuente", "Desde", "Hasta", "Filas", "Detalle"],
    "Diccionario": ["Campo", "Definicion"],
}
DEFINITIONS = [
    ("Periodo", "Fechas inclusivas en America/Lima. Por defecto: 2026-07-01 hasta ayer en Lima."),
    ("Agentes_dia", "Una consulta oficial /reports/conversations por agente y dia. La pertenencia al usuario usa userIds, que incluye participacion historica."),
    ("Agentes_mes", "Consulta oficial independiente por agente y mes. No sumar conversaciones diarias para reconstruir el mes: puede repetirse un episodio."),
    ("Conversaciones_participadas", "users[].conversations del reporte oficial: episodios iniciados o resueltos en el periodo en los que participo el usuario. No es aditivo entre agentes."),
    ("Iniciadas_en_cohorte", "created.total del reporte filtrado por userId; conversaciones iniciadas en el periodo donde participo el usuario."),
    ("Resueltas_en_cohorte", "resolved.total del reporte filtrado por userId; conversaciones resueltas en el periodo, incluso si comenzaron antes."),
    ("Primera_respuesta_agente_seg", "users[].avgFirstResponseSeconds: desde que el agente tomo la conversacion hasta su primer mensaje. Promedio oficial, segundos calendario."),
    ("Atencion_agente_seg", "users[].avgHandlingSeconds, promedio oficial en segundos calendario."),
    ("Primera_respuesta_cohorte_seg", "created.avgFirstResponseSeconds del conjunto de conversaciones filtrado. Puede incluir mensajes fuera de Whaticket; no equivale al promedio del agente."),
    ("Sin_respuesta_al_corte / En_curso_al_corte", "Estado al momento de consulta; cambia al actualizar y no debe sumarse como backlog mensual historico."),
    ("CSAT", "csat.byUser para el usuario; solo encuestas disponibles. El promedio excluye casos sin respuesta."),
    ("Mensajes", "Solo con --include-messages: mensajes de agentes y notas con userId comprobado. No se exporta cuerpo, telefono ni nombre del cliente."),
    ("Respuestas", "Mensajes salientes enviados por usuario, excluyendo notas, borrados y programados no enviados (ack=-4). No equivale a chats atendidos."),
    ("Min_espera_bloque_cliente", "Minutos calendario desde el primer mensaje del bloque consecutivo de cliente hasta la primera respuesta humana del bloque. Es una medida observada, distinta del KPI oficial de primera respuesta."),
    ("Cobertura de acciones", "La API de tickets no ofrece filtro historico por participante. Se recorren todos los chats con updatedAt >= inicio, sin filtrar propietario actual. Un chat que cambie durante la paginacion puede omitirse; repetir la extraccion estabiliza el corte."),
    ("Atribucion", "No se infieren transferencias, resoluciones, asignaciones ni actividad de mensajes cuyo userId sea nulo. Ser supervisora no convierte acciones ajenas en acciones de Yesika."),
    ("Seguridad", "Exportacion sin texto ni datos de contacto. Solo GET /me, /users, /reports/conversations y, opcionalmente, /tickets y /tickets/{id}/messages."),
]
LOG = logging.getLogger("whaticket_performance")


def normalized(value: object) -> str:
    value = unicodedata.normalize("NFKD", str(value or ""))
    return "".join(ch for ch in value.casefold() if not unicodedata.combining(ch)).strip()


def local_date(value: str) -> datetime:
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        raise ValueError("La API devolvio una fecha sin zona horaria")
    return parsed.astimezone(LIMA)


def periods(start: date, end: date):
    current = start
    while current <= end:
        last = current.replace(day=monthrange(current.year, current.month)[1])
        stop = min(last, end)
        yield current, stop
        current = stop + timedelta(days=1)


class Client:
    def __init__(self, token: str):
        self.session = requests.Session()
        self.session.headers.update({"Authorization": f"Bearer {token}", "Accept": "application/json"})
        retry = Retry(total=4, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504],
                      allowed_methods=["GET"], respect_retry_after_header=True)
        self.session.mount("https://", HTTPAdapter(max_retries=retry))

    def get(self, path: str, **params):
        time.sleep(0.13)  # Below the documented 600 requests/minute limit.
        response = self.session.get(API + path, params=params or None, timeout=(10, 45), allow_redirects=False)
        if response.status_code != 200:
            hint = {401: "Token invalido o vencido", 403: "Permisos insuficientes"}.get(response.status_code, "Revisa la API")
            raise RuntimeError(f"GET {path}: HTTP {response.status_code}. {hint}")
        return response.json()

    def close(self):
        self.session.close()


def resolve_users(users: list, overrides: dict[str, str]):
    selected = {}
    for name in NAMES:
        if name in overrides:
            matches = [u for u in users if str(u.get("id")) == overrides[name]]
        else:
            # A first-name token match avoids matching another agent's surname.
            matches = [u for u in users if normalized(u.get("name")).split(" ")[0] == normalized(name)]
        if len(matches) != 1:
            raise ValueError(f"No se encontro un usuario unico para {name}. Usa --user '{name}=UUID' (coincidencias: {len(matches)}).")
        selected[name] = str(matches[0]["id"])
    if len(set(selected.values())) != len(selected):
        raise ValueError("Los tres agentes deben tener IDs diferentes")
    return selected


def report_row(report: dict, name: str, user_id: str):
    if report.get("timezone") != "America/Lima":
        raise ValueError("La zona horaria de la empresa no es America/Lima")
    created, resolved = report["created"], report["resolved"]
    if not isinstance(created.get("total"), int) or not isinstance(resolved.get("total"), int):
        raise ValueError("El informe de conversaciones esta incompleto")
    user = next((u for u in report.get("users", []) if str(u.get("id")) == user_id), {})
    csat = next((u for u in report.get("csat", {}).get("byUser", []) if str(u.get("id")) == user_id), {})
    return [name, user_id, user.get("conversations", 0), created["total"], resolved["total"],
            created.get("noResponse"), created.get("inProgress"), user.get("avgFirstResponseSeconds"),
            user.get("avgHandlingSeconds"), created.get("avgFirstResponseSeconds"),
            csat.get("sent", 0), csat.get("responded", 0), csat.get("avgRating") if csat.get("responded", 0) else None]


def fetch_reports(client, selected, start, end):
    daily, monthly = [], []
    for first, last in periods(start, end):
        for name, uid in selected.items():
            LOG.info("Informe mensual %s: %s a %s", name, first, last)
            data = client.get("/reports/conversations", dateFrom=str(first), dateTo=str(last), userIds=uid)
            monthly.append([first, last, first.strftime("%Y-%m"), *report_row(data, name, uid)])
        day = first
        while day <= last:
            for name, uid in selected.items():
                data = client.get("/reports/conversations", dateFrom=str(day), dateTo=str(day), userIds=uid)
                daily.append([day, day.strftime("%Y-%m"), *report_row(data, name, uid)])
            day += timedelta(days=1)
        LOG.info("Serie diaria terminada: %s", first.strftime("%Y-%m"))
    return daily, monthly


def pages_of_tickets(client, start):
    seen_cursors = set()
    params = {}
    while True:
        data = client.get("/tickets", **params)
        tickets = data.get("tickets")
        if not isinstance(tickets, list):
            raise ValueError("Respuesta /tickets incompleta")
        for ticket in tickets:
            if local_date(ticket["updatedAt"]).date() < start:
                return
            yield ticket
        if not data.get("hasMore", False):
            return
        if not tickets:
            return  # A full preceding page may have no successor.
        last = tickets[-1]
        cursor = (last["updatedAt"], last["id"])
        if cursor in seen_cursors:
            raise ValueError("Cursor repetido al listar chats")
        seen_cursors.add(cursor)
        params = {"cursorUpdatedAt": cursor[0], "cursorId": cursor[1]}


def messages_of_ticket(client, ticket_id, start):
    seen_cursors = set()
    found = {}
    params = {}
    while True:
        data = client.get(f"/tickets/{ticket_id}/messages", **params)
        page = data.get("messages")
        if not isinstance(page, list):
            raise ValueError(f"Mensajes invalidos en chat {ticket_id}")
        for message in page:
            if local_date(message["createdAt"]).date() >= start:
                found[message["id"]] = message
        if not data.get("hasMoreBefore", False) or (page and local_date(page[0]["createdAt"]).date() < start):
            break
        if not page:
            raise ValueError(f"Paginacion vacia en chat {ticket_id}")
        first = page[0]
        cursor = (first["createdAt"], first["id"])
        if cursor in seen_cursors:
            raise ValueError(f"Cursor repetido en chat {ticket_id}")
        seen_cursors.add(cursor)
        params = {"cursor": cursor[0], "cursorId": cursor[1], "direction": "before"}
    return sorted(found.values(), key=lambda m: (m["createdAt"], m["id"]))


def fetch_actions(client, selected, start, end):
    by_id = {uid: name for name, uid in selected.items()}
    rows, seen_tickets = [], set()
    visited = 0
    for ticket in pages_of_tickets(client, start):
        ticket_id = str(ticket["id"])
        if ticket_id in seen_tickets:
            continue
        seen_tickets.add(ticket_id)
        visited += 1
        pending_at, pending_count = None, 0
        for message in messages_of_ticket(client, ticket_id, start):
            when = local_date(message["createdAt"])
            if when.date() > end or message.get("isDeleted") or message.get("ack") == -4:
                continue
            if message.get("fromMe") is False and not message.get("isNote"):
                if pending_at is None:
                    pending_at = when
                pending_count += 1
                continue
            if message.get("fromMe") is not True:
                continue
            uid = str(message.get("userId") or "")
            if uid not in by_id:
                continue
            note = message.get("isNote") is True
            wait = round((when - pending_at).total_seconds() / 60, 3) if pending_at and not note else None
            rows.append([when.replace(tzinfo=None), when.strftime("%Y-%m"), str(message["id"]), ticket_id,
                         by_id[uid], uid, "Nota interna" if note else "Respuesta", message.get("mediaType") or "texto",
                         wait, pending_count if wait is not None else None])
            if not note:
                pending_at, pending_count = None, 0
        if visited % 100 == 0:
            LOG.info("Chats revisados: %s; acciones atribuibles: %s", visited, len(rows))
    LOG.info("Barrido terminado: %s chats revisados", visited)
    rows.sort(key=lambda r: (r[0], r[2]))
    return rows, visited


def action_summaries(messages):
    daily, chats = defaultdict(lambda: {"replies": 0, "notes": 0, "chats": set(), "wait": []}), defaultdict(lambda: {"times": [], "replies": 0, "notes": 0})
    for row in messages:
        when, month, _, ticket, name, uid, action, _, wait, _ = row
        key = (when.date(), month, name, uid)
        item = daily[key]
        item["chats"].add(ticket)
        chat = chats[(ticket, name, uid)]
        chat["times"].append(when)
        if action == "Respuesta":
            item["replies"] += 1
            chat["replies"] += 1
            if wait is not None:
                item["wait"].append(wait)
        else:
            item["notes"] += 1
            chat["notes"] += 1
    day_rows = []
    for (day, month, name, uid), data in sorted(daily.items()):
        waits = sorted(data["wait"])
        mid = len(waits) // 2
        median = ((waits[mid] + waits[~mid]) / 2) if waits else None
        day_rows.append([day, month, name, uid, data["replies"], data["notes"], len(data["chats"]),
                         len(waits), round(sum(waits) / len(waits), 3) if waits else None, median])
    chat_rows = [[ticket, name, uid, min(data["times"]), max(data["times"]), data["replies"], data["notes"]]
                 for (ticket, name, uid), data in sorted(chats.items())]
    return day_rows, chat_rows


def write_book(destination, tables, start, end, selected, actions_checked, messages_enabled):
    book = Workbook()
    book.remove(book.active)
    for sheet_name, headings in HEADERS.items():
        ws = book.create_sheet(sheet_name)
        ws.append(headings)
        rows = tables.get(sheet_name, [])
        if len(rows) > 1_048_575:
            raise ValueError(f"{sheet_name} supera el limite de filas de Excel")
        for row in rows:
            ws.append(row)
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"  # Disable Excel formula interpretation of API-derived values.
                if isinstance(cell.value, (date, datetime)):
                    cell.number_format = "yyyy-mm-dd hh:mm:ss" if isinstance(cell.value, datetime) else "yyyy-mm-dd"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.font = Font(color="FFFFFF", bold=True)
        for i, title in enumerate(headings, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(max(len(title) + 2, 17), 38)
    coverage = book["Cobertura"]
    coverage.append(["Informes diarios", start, end, len(tables.get("Agentes_dia", [])), "Tres usuarios; consultas individuales por dia"])
    coverage.append(["Informes mensuales", start, end, len(tables.get("Agentes_mes", [])), "Tres usuarios; consulta independiente por mes"])
    coverage.append(["Mensajes API" if messages_enabled else "Mensajes no solicitados", start, end,
                     len(tables.get("Mensajes", [])), f"Chats visitados: {actions_checked}" if messages_enabled else "Ejecutar con --include-messages"])
    coverage.append(["Identidades", start, end, len(selected), "; ".join(f"{name}={uid}" for name, uid in selected.items()) or "Plantilla sin datos"])
    coverage.append(["Consulta UTC", datetime.now(timezone.utc).replace(tzinfo=None), None, None, "Corte historico sujeto a cambios del servicio"])
    for row in DEFINITIONS:
        book["Diccionario"].append(row)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as temp:
        staged = Path(temp.name)
    try:
        book.save(staged)
        os.replace(staged, destination)
    finally:
        staged.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--start", type=date.fromisoformat, default=date(2026, 7, 1))
    parser.add_argument("--end", type=date.fromisoformat, help="Inclusive; defaults to yesterday in Lima")
    parser.add_argument("--include-messages", action="store_true", help="Scan all relevant chats for attributable messages and notes")
    parser.add_argument("--user", action="append", default=[], metavar="NAME=UUID", help="Override an ambiguous Whaticket user: Brenda, Rocio or Yesika")
    parser.add_argument("--output", type=Path, default=ROOT / "resultados" / "desempeno_whaticket.xlsx")
    parser.add_argument("--template", action="store_true", help="Create an empty workbook; no API token required")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    end = args.end or datetime.now(LIMA).date() - timedelta(days=1)
    if args.start > end or end >= datetime.now(LIMA).date():
        parser.error("El rango debe terminar antes del dia actual en Lima")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("--output debe ser un archivo .xlsx")
    try:
        if args.template:
            write_book(args.output, {}, args.start, end, {}, 0, False)
        else:
            load_dotenv(ROOT / ".env")
            token = os.getenv("WHATICKET_TOKEN", "").strip()
            if not token:
                raise ValueError("Configura WHATICKET_TOKEN en .env o como variable de entorno")
            overrides = {}
            for mapping in args.user:
                name, separator, uid = mapping.partition("=")
                if not separator or name not in NAMES or not uid or name in overrides:
                    raise ValueError("Usa --user Brenda=UUID, --user Rocio=UUID o --user Yesika=UUID")
                overrides[name] = uid
            client = Client(token)
            try:
                info = client.get("/me")
                required = {"reports:view", "users:view"}
                if args.include_messages:
                    required.update({"tickets:view", "tickets:viewAll", "tickets:viewPending"})
                missing = required - set(info.get("permissions", []))
                if missing:
                    raise ValueError("Faltan permisos para el token: " + ", ".join(sorted(missing)))
                user_data = client.get("/users")
                users = user_data if isinstance(user_data, list) else user_data.get("users", [])
                selected = resolve_users(users, overrides)
                daily, monthly = fetch_reports(client, selected, args.start, end)
                messages, checked = fetch_actions(client, selected, args.start, end) if args.include_messages else ([], 0)
            finally:
                client.close()
            action_days, action_chats = action_summaries(messages)
            tables = {"Agentes_dia": daily, "Agentes_mes": monthly, "Mensajes": messages,
                      "Acciones_dia": action_days, "Chats_acciones": action_chats}
            write_book(args.output, tables, args.start, end, selected, checked, args.include_messages)
    except (OSError, KeyError, TypeError, ValueError, RuntimeError, requests.RequestException) as exc:
        parser.exit(1, f"Error: {exc}\n")
    print(f"Excel generado: {args.output.resolve()}")


if __name__ == "__main__":
    main()

