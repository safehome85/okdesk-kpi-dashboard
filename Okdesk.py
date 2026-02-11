import sys
import os
import asyncio
import aiohttp
import requests
import logging
import time
import configparser
from threading import Lock
from asyncio import sleep as async_sleep
from datetime import datetime, timedelta

import urllib3
from urllib3.exceptions import InsecureRequestWarning

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QComboBox,
    QDateEdit, QPushButton, QTableWidget, QTableWidgetItem, QGroupBox,
    QHeaderView, QSizePolicy, QSplitter, QFrame, QMessageBox, QListWidget,
    QAbstractItemView,
)
from PyQt5.QtCore import QDate, Qt, QSize, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QColor

from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import matplotlib

urllib3.disable_warnings(InsecureRequestWarning)
# Чтобы в консоли были видны логи скрипта (пагинация, API), отключаем DEBUG у matplotlib
matplotlib.set_loglevel("warning")

logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s - %(levelname)s - %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Конфигурация: читаем settings.ini рядом со скриптом
# ---------------------------------------------------------------------------
_cfg = configparser.ConfigParser()
_cfg.read(os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.ini"), encoding="utf-8")

API_TOKEN: str = _cfg.get("DEFAULT", "API_TOKEN", fallback="")
ACCOUNT: str = _cfg.get("DEFAULT", "ACCOUNT", fallback="")

if not API_TOKEN or not ACCOUNT:
    logging.critical("API_TOKEN или ACCOUNT не заданы в settings.ini!")
    sys.exit(1)

BASE_URL = f"https://{ACCOUNT}.okdesk.ru/api/v1"
GROUPS_URL = f"{BASE_URL}/employees/groups"
ISSUES_URL = f"{BASE_URL}/issues/list"


# ---------------------------------------------------------------------------
# Rate Limiter (не более 5 запросов в секунду)
# ---------------------------------------------------------------------------
class RateLimiter:
    def __init__(self, max_calls: int, period: float):
        self.max_calls = max_calls
        self.period = period
        self.calls: list[float] = []
        self.lock = Lock()

    def acquire(self):
        with self.lock:
            now = time.time()
            self.calls = [t for t in self.calls if now - t < self.period]
            if len(self.calls) >= self.max_calls:
                sleep_time = self.period - (now - self.calls[0])
                if sleep_time > 0:
                    time.sleep(sleep_time)
                now = time.time()
                self.calls = [t for t in self.calls if now - t < self.period]
            self.calls.append(time.time())

    async def async_acquire(self):
        while True:
            now = time.time()
            with self.lock:
                self.calls = [t for t in self.calls if now - t < self.period]
                if len(self.calls) < self.max_calls:
                    self.calls.append(now)
                    return
                sleep_time = self.period - (now - self.calls[0])
            if sleep_time > 0:
                log.debug("RateLimiter: ждём %.2f с", sleep_time)
                await async_sleep(sleep_time)


_rate_limiter = RateLimiter(max_calls=5, period=1)


def rate_limited(func):
    def wrapper(*args, **kwargs):
        _rate_limiter.acquire()
        return func(*args, **kwargs)
    return wrapper


def async_rate_limited(func):
    async def wrapper(*args, **kwargs):
        await _rate_limiter.async_acquire()
        return await func(*args, **kwargs)
    return wrapper


# ---------------------------------------------------------------------------
# API-функции
# ---------------------------------------------------------------------------
@rate_limited
def fetch_groups() -> list[dict]:
    """GET /api/v1/employees/groups — список групп с сотрудниками."""
    log.debug("Загрузка групп: GET %s", GROUPS_URL.split("?")[0])
    try:
        resp = requests.get(GROUPS_URL, params={"api_token": API_TOKEN}, verify=False)
        resp.raise_for_status()
        data = resp.json()
        log.debug("Группы загружены: %s шт.", len(data) if isinstance(data, list) else 0)
        return data
    except requests.RequestException as e:
        log.error("Ошибка загрузки групп: %s", e)
        return []


@async_rate_limited
async def _async_fetch(session: aiohttp.ClientSession, url: str, params: dict):
    log.debug("HTTP GET %s (params: %s)", url.split("?")[0], list(params.keys()))
    try:
        async with session.get(url, params=params, ssl=False, timeout=aiohttp.ClientTimeout(total=120, connect=30)) as resp:
            log.debug("Ответ получен: status=%s", resp.status)
            body = await resp.json()
            if resp.status == 422:
                log.error("API 422 Unprocessable Entity: %s", body)
                return None
            resp.raise_for_status()
            if isinstance(body, dict) and "errors" in body:
                log.error("API вернул ошибки: %s", body["errors"])
                return None
            cnt = len(body) if isinstance(body, list) else "?"
            log.debug("Успех: получено записей: %s", cnt)
            return body
    except aiohttp.ClientError as e:
        log.error("Ошибка асинхронного запроса: %s", e)
        return None


async def _fetch_issues_page(session: aiohttp.ClientSession, params: dict) -> list[dict] | None:
    """Один запрос к issues/list. Возвращает список заявок или None при ошибке/422."""
    log.debug("Запрос страницы заявок: %s — %s", params.get("created_since", ""), params.get("created_until", ""))
    data = await _async_fetch(session, ISSUES_URL, params)
    return data if isinstance(data, list) else None


def _issue_in_date_range(issue: dict, start_date: str, end_date: str) -> bool:
    """Проверяет, что created_at заявки попадает в диапазон [start_date, end_date] (включительно)."""
    created = issue.get("created_at") or ""
    if not created:
        return False
    # Берём только дату (YYYY-MM-DD)
    created_date = created.split("T")[0] if "T" in created else created[:10]
    return start_date <= created_date <= end_date


def _split_period(start_date: str, end_date: str, chunk_days: int) -> list[tuple[str, str]]:
    """Разбивает период на подпериоды по chunk_days дней. Возвращает список (start, end) в формате YYYY-MM-DD."""
    start = datetime.strptime(start_date, "%Y-%m-%d").date()
    end = datetime.strptime(end_date, "%Y-%m-%d").date()
    out: list[tuple[str, str]] = []
    while start <= end:
        chunk_end = min(start + timedelta(days=chunk_days - 1), end)
        out.append((start.strftime("%Y-%m-%d"), chunk_end.strftime("%Y-%m-%d")))
        start = chunk_end + timedelta(days=1)
    return out


async def fetch_issues_for_employee(
    session: aiohttp.ClientSession,
    employee_id: int,
    start_date: str,
    end_date: str,
) -> list[dict]:
    """Загружает заявки за период. В okdesk_api_документация.txt для issues/list в 422 указан только
    sorting.direction; page/from_id для заявок не документированы (в отличие от companies/list и др.).
    Пагинация по from_id не работает, поэтому период разбивается на подпериоды (недели/дни),
    по каждому — отдельный запрос с created_since/created_until, результаты объединяются."""
    log.debug("fetch_issues_for_employee: старт, employee_id=%s, период %s — %s", employee_id, start_date, end_date)
    page_size = 50
    params_full = {
        "api_token": API_TOKEN,
        "assignee_ids[]": employee_id,
        "page[size]": page_size,
        "fields[issue]": "id,title,created_at,completed_at,reacted_at,status,assignee,rate",
    }
    params_minimal = {
        "api_token": API_TOKEN,
        "page[size]": page_size,
        "fields[issue]": "id,title,created_at,completed_at,reacted_at,status,assignee,rate",
    }

    def make_params(base: dict, c_start: str, c_end: str) -> dict:
        p = dict(base)
        p["created_since"] = c_start
        p["created_until"] = c_end
        return p

    all_issues: list[dict] = []
    seen_ids: set = set()
    # Сначала подпериоды по 7 дней
    chunks = _split_period(start_date, end_date, 7)
    for c_start, c_end in chunks:
        params = make_params(params_full, c_start, c_end)
        data = await _fetch_issues_page(session, params)
        if data is None:
            log.debug("Запрос с assignee_ids за %s—%s вернул None, пробуем без фильтра", c_start, c_end)
            params = make_params(params_minimal, c_start, c_end)
            data = await _fetch_issues_page(session, params)
            if data is None:
                continue
            filter_by_assignee = True
        else:
            filter_by_assignee = False
        # Если за подпериод пришло 50 — возможно, есть ещё; разбиваем на дни и запрашиваем каждый день
        if len(data) >= page_size:
            day_chunks = _split_period(c_start, c_end, 1)
            chunk_issues: list[dict] = []
            for d_start, d_end in day_chunks:
                p = make_params(params_full if not filter_by_assignee else params_minimal, d_start, d_end)
                sub = await _fetch_issues_page(session, p)
                if sub is None:
                    p = make_params(params_minimal, d_start, d_end)
                    sub = await _fetch_issues_page(session, p)
                if sub:
                    chunk_issues.extend(sub)
            by_id: dict = {}
            for issue in chunk_issues:
                iid = issue.get("id")
                if iid is not None:
                    by_id[iid] = issue
            data = list(by_id.values())
        log.debug("Сотрудник %s: подпериод %s—%s, получено %s, всего накоплено до фильтра %s", employee_id, c_start, c_end, len(data), len(all_issues))
        for issue in data:
            if filter_by_assignee:
                assignee = issue.get("assignee") or {}
                if assignee.get("id") != employee_id:
                    continue
            if not _issue_in_date_range(issue, start_date, end_date):
                continue
            iid = issue.get("id")
            if iid is not None and iid in seen_ids:
                continue
            if iid is not None:
                seen_ids.add(iid)
            all_issues.append(issue)
    log.debug("fetch_issues_for_employee: конец, employee_id=%s, всего заявок в периоде %s", employee_id, len(all_issues))
    return all_issues


async def fetch_all_issues(
    employee_ids: list[int],
    start_date: str,
    end_date: str,
) -> list[dict]:
    """Загружает заявки для набора сотрудников (параллельно)."""
    log.debug("fetch_all_issues: старт, сотрудников=%s, период %s — %s", len(employee_ids), start_date, end_date)
    all_issues: list[dict] = []
    async with aiohttp.ClientSession() as session:
        tasks = [
            fetch_issues_for_employee(session, eid, start_date, end_date)
            for eid in employee_ids
        ]
        log.debug("Запуск %s задач asyncio.gather", len(tasks))
        results = await asyncio.gather(*tasks)
        log.debug("asyncio.gather завершён, результатов: %s", len(results))
        for i, issues in enumerate(results):
            all_issues.extend(issues)
            log.debug("Сотрудник %s: добавлено %s заявок", employee_ids[i] if i < len(employee_ids) else i, len(issues))
    log.debug("fetch_all_issues: конец, всего заявок %s", len(all_issues))
    return all_issues


# ---------------------------------------------------------------------------
# Расчёт среднего времени решения
# ---------------------------------------------------------------------------
def _parse_dt(value: str) -> datetime | None:
    """Парсит дату из API Okdesk (ISO 8601, возможно с : во временной зоне +03:00)."""
    if not value:
        return None
    # Убираем двоеточие в смещении, т.к. %z в Python ожидает +0300, а не +03:00
    s = value.strip()
    if len(s) >= 6 and s[-3] == ":" and (s[-6] in "+-"):
        s = s[:-3] + s[-2:]  # +03:00 -> +0300
    for fmt in (
        "%Y-%m-%dT%H:%M:%S.%f%z",
        "%Y-%m-%dT%H:%M:%S%z",
        "%Y-%m-%dT%H:%M:%S.%f",
        "%Y-%m-%dT%H:%M:%S",
    ):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    log.warning("Не удалось разобрать дату: %s", value)
    return None


def format_duration_minutes(total_minutes: float) -> str:
    """Преобразует минуты в строку вида «N д. HH ч. MM мин.»."""
    if total_minutes < 0:
        return "—"
    days = int(total_minutes // (24 * 60))
    remainder = total_minutes - days * 24 * 60
    hours = int(remainder // 60)
    minutes = int(remainder % 60)
    parts: list[str] = []
    if days:
        parts.append(f"{days} д.")
    if hours or days:
        parts.append(f"{hours} ч.")
    parts.append(f"{minutes} мин.")
    return " ".join(parts)


def calculate_resolution_stats(issues: list[dict]) -> dict:
    """
    Возвращает:
    {
        "total_issues": int,
        "resolved_count": int,
        "avg_minutes": float | None,   — среднее время решения
        "min_minutes": float | None, "max_minutes": float | None,
        "reaction_count": int,         — заявок с заполненным reacted_at
        "avg_reaction_minutes": float | None, "min_reaction_minutes": float | None, "max_reaction_minutes": float | None,
        "per_employee": {emp_name: {"count": int, "avg_min": float, "durations": [float], "reaction_durations": [float], "avg_reaction_min": float}}
    }
    """
    durations: list[float] = []
    reaction_durations: list[float] = []
    per_employee: dict[str, dict] = {}
    ratings_bad = 0
    ratings_normal = 0
    ratings_good = 0

    for issue in issues:
        # Оценки: считаем по всем заявкам, у которых есть rate (API может вернуть объект или строку)
        rate_raw = issue.get("rate")
        if isinstance(rate_raw, dict):
            rate_value = (rate_raw.get("value") or "").lower()
        elif isinstance(rate_raw, str):
            rate_value = rate_raw.strip().lower()
        else:
            rate_value = ""
        if rate_value:
            if rate_value in ("bad", "poor", "low"):
                ratings_bad += 1
            elif rate_value == "normal":
                ratings_normal += 1
            elif rate_value in ("good", "high"):
                ratings_good += 1

        status = issue.get("status", {})
        code = status.get("code", "")
        if code not in ("completed", "closed"):
            continue
        created = _parse_dt(issue.get("created_at", ""))
        completed = _parse_dt(issue.get("completed_at", ""))
        if created is None or completed is None:
            continue
        delta_min = (completed - created).total_seconds() / 60.0
        if delta_min < 0:
            continue
        durations.append(delta_min)

        # Время реакции: от создания до reacted_at
        reacted = _parse_dt(issue.get("reacted_at", ""))
        reaction_min: float | None = None
        if created is not None and reacted is not None:
            reaction_min = (reacted - created).total_seconds() / 60.0
            if reaction_min >= 0:
                reaction_durations.append(reaction_min)

        assignee = issue.get("assignee") or {}
        emp_name = assignee.get("name", "Не назначен")
        if emp_name not in per_employee:
            per_employee[emp_name] = {"count": 0, "durations": [], "reaction_durations": []}
        per_employee[emp_name]["count"] += 1
        per_employee[emp_name]["durations"].append(delta_min)
        if reaction_min is not None:
            per_employee[emp_name]["reaction_durations"].append(reaction_min)

    for emp_name, info in per_employee.items():
        durs = info["durations"]
        info["avg_min"] = sum(durs) / len(durs) if durs else 0
        r_durs = info["reaction_durations"]
        info["avg_reaction_min"] = sum(r_durs) / len(r_durs) if r_durs else None

    return {
        "total_issues": len(issues),
        "resolved_count": len(durations),
        "avg_minutes": (sum(durations) / len(durations)) if durations else None,
        "min_minutes": min(durations) if durations else None,
        "max_minutes": max(durations) if durations else None,
        "reaction_count": len(reaction_durations),
        "avg_reaction_minutes": (sum(reaction_durations) / len(reaction_durations)) if reaction_durations else None,
        "min_reaction_minutes": min(reaction_durations) if reaction_durations else None,
        "max_reaction_minutes": max(reaction_durations) if reaction_durations else None,
        "ratings_bad": ratings_bad,
        "ratings_normal": ratings_normal,
        "ratings_good": ratings_good,
        "per_employee": per_employee,
    }


# ---------------------------------------------------------------------------
# Фоновый поток для загрузки данных
# ---------------------------------------------------------------------------
class DataLoaderThread(QThread):
    finished = pyqtSignal(dict)   # stats dict
    error = pyqtSignal(str)

    def __init__(self, employee_ids: list[int], start_date: str, end_date: str):
        super().__init__()
        self.employee_ids = employee_ids
        self.start_date = start_date
        self.end_date = end_date

    def run(self):
        log.debug("DataLoaderThread.run: поток запущен")
        try:
            log.debug("DataLoaderThread: создаём event loop")
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            log.debug("DataLoaderThread: вызываем fetch_all_issues")
            issues = loop.run_until_complete(
                fetch_all_issues(self.employee_ids, self.start_date, self.end_date)
            )
            log.debug("DataLoaderThread: fetch_all_issues вернул %s заявок, закрываем loop", len(issues))
            loop.close()
            log.debug("DataLoaderThread: считаем статистику")
            stats = calculate_resolution_stats(issues)
            log.debug("DataLoaderThread: статистика готова, шлём сигнал finished")
            self.finished.emit(stats)
            log.debug("DataLoaderThread.run: завершён успешно")
        except Exception as exc:
            log.exception("Ошибка в DataLoaderThread")
            self.error.emit(str(exc))


# ---------------------------------------------------------------------------
# Главное окно
# ---------------------------------------------------------------------------
class ResolutionTimeDashboard(QWidget):

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Среднее время решения заявок — Okdesk")
        self.setMinimumSize(900, 600)

        self.groups: list[dict] = []
        self._loader: DataLoaderThread | None = None

        self._build_ui()
        self._load_groups()

    # ---- UI ---------------------------------------------------------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # --- Заголовок ---
        title = QLabel("Среднее время решения заявок")
        title.setFont(QFont("Segoe UI", 16, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("color: #1565C0; padding: 6px 0;")
        root.addWidget(title)

        # --- Панель фильтров ---
        filter_box = QGroupBox("Фильтры")
        filter_box.setStyleSheet(
            "QGroupBox { font-weight: bold; font-size: 11pt; border: 1px solid #bbb; "
            "border-radius: 6px; margin-top: 10px; padding: 14px 10px 10px 10px; } "
            "QGroupBox::title { subcontrol-origin: margin; left: 14px; padding: 0 6px; }"
        )
        fl = QHBoxLayout(filter_box)
        fl.setSpacing(18)

        # Период
        period_frame = QVBoxLayout()
        period_frame.setSpacing(4)
        period_frame.addWidget(QLabel("Дата начала:"))
        self.start_date = QDateEdit()
        self.start_date.setDate(QDate.currentDate().addMonths(-1))
        self.start_date.setCalendarPopup(True)
        self.start_date.setDisplayFormat("dd.MM.yyyy")
        period_frame.addWidget(self.start_date)
        period_frame.addWidget(QLabel("Дата окончания:"))
        self.end_date = QDateEdit()
        self.end_date.setDate(QDate.currentDate())
        self.end_date.setCalendarPopup(True)
        self.end_date.setDisplayFormat("dd.MM.yyyy")
        period_frame.addWidget(self.end_date)
        fl.addLayout(period_frame)

        # Группа
        group_frame = QVBoxLayout()
        group_frame.setSpacing(4)
        group_frame.addWidget(QLabel("Ответственная группа:"))
        self.group_combo = QComboBox()
        self.group_combo.setMinimumWidth(200)
        self.group_combo.currentIndexChanged.connect(self._on_group_changed)
        group_frame.addWidget(self.group_combo)
        group_frame.addStretch()
        fl.addLayout(group_frame)

        # Сотрудники (мультивыбор)
        emp_frame = QVBoxLayout()
        emp_frame.setSpacing(4)
        emp_frame.addWidget(QLabel("Сотрудники (несколько):"))
        self.employee_list = QListWidget()
        self.employee_list.setMinimumWidth(220)
        self.employee_list.setMinimumHeight(120)
        self.employee_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.employee_list.setUniformItemSizes(True)
        emp_frame.addWidget(self.employee_list)
        emp_btn_layout = QHBoxLayout()
        self._btn_select_all = QPushButton("Выбрать всех")
        self._btn_select_all.clicked.connect(self._select_all_employees)
        self._btn_clear_selection = QPushButton("Снять выбор")
        self._btn_clear_selection.clicked.connect(self.employee_list.clearSelection)
        emp_btn_layout.addWidget(self._btn_select_all)
        emp_btn_layout.addWidget(self._btn_clear_selection)
        emp_frame.addLayout(emp_btn_layout)
        emp_frame.addStretch()
        fl.addLayout(emp_frame)

        # Кнопка
        btn_frame = QVBoxLayout()
        btn_frame.setSpacing(4)
        btn_frame.addStretch()
        self.calc_btn = QPushButton("  Рассчитать  ")
        self.calc_btn.setStyleSheet(
            "QPushButton { background-color: #1976D2; color: white; font-size: 11pt; "
            "font-weight: bold; padding: 8px 22px; border-radius: 5px; }"
            "QPushButton:hover { background-color: #1565C0; }"
            "QPushButton:pressed { background-color: #0D47A1; }"
            "QPushButton:disabled { background-color: #90CAF9; }"
        )
        self.calc_btn.clicked.connect(self._on_calculate)
        btn_frame.addWidget(self.calc_btn)
        btn_frame.addStretch()
        fl.addLayout(btn_frame)

        root.addWidget(filter_box)

        # --- Сводка ---
        self.summary_box = QGroupBox("Результат")
        self.summary_box.setStyleSheet(
            "QGroupBox { font-weight: bold; font-size: 11pt; border: 1px solid #bbb; "
            "border-radius: 6px; margin-top: 10px; padding: 14px 10px 10px 10px; } "
            "QGroupBox::title { subcontrol-origin: margin; left: 14px; padding: 0 6px; }"
        )
        sl = QHBoxLayout(self.summary_box)

        # Храним ссылки на виджеты значений, чтобы гарантированно обновлять их
        self._metric_frames = []
        self._metric_value_labels = []
        for caption, default in [
            ("Среднее время решения", "—"),
            ("Среднее время реакции", "—"),
            ("Минимальное", "—"),
            ("Максимальное", "—"),
            ("Заявок решено", "—"),
            ("Всего заявок", "—"),
            ("Оценок: плохо", "—"),
            ("Оценок: средне", "—"),
            ("Оценок: хорошо", "—"),
        ]:
            frame, value_lbl = self._make_metric_label(caption, default)
            self._metric_frames.append(frame)
            self._metric_value_labels.append(value_lbl)
            sl.addWidget(frame)

        root.addWidget(self.summary_box)

        # --- Сплиттер: таблица + график ---
        splitter = QSplitter(Qt.Vertical)
        root.addWidget(splitter, 1)

        # График
        self.figure = Figure(figsize=(10, 4))
        self.canvas = FigureCanvas(self.figure)
        self.canvas.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        splitter.addWidget(self.canvas)

        # Таблица по сотрудникам
        table_box = QGroupBox("По сотрудникам")
        table_box.setStyleSheet(
            "QGroupBox { font-weight: bold; font-size: 10pt; border: 1px solid #bbb; "
            "border-radius: 6px; margin-top: 10px; padding: 14px 10px 10px 10px; } "
            "QGroupBox::title { subcontrol-origin: margin; left: 14px; padding: 0 6px; }"
        )
        tl = QVBoxLayout(table_box)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels([
            "Сотрудник", "Решено заявок", "Ср. время решения", "Ср. время реакции", "Мин. время", "Макс. время"
        ])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        for col in range(1, 6):
            header.setSectionResizeMode(col, QHeaderView.ResizeToContents)
        header.setFixedHeight(30)
        self.table.setStyleSheet(
            "QTableWidget { font-size: 9pt; background-color: #fafafa; gridline-color: #ccc; }"
            "QHeaderView::section { background-color: #1976D2; color: white; "
            "font-weight: bold; padding: 4px; }"
            "QTableWidget::item:selected { background-color: #90CAF9; }"
            "QTableWidget::item:hover { background-color: #BBDEFB; }"
        )
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        tl.addWidget(self.table)

        splitter.addWidget(table_box)
        splitter.setStretchFactor(0, 2)
        splitter.setStretchFactor(1, 1)

    @staticmethod
    def _make_metric_label(caption: str, value: str) -> tuple:
        """Возвращает (frame, value_label) для прямого обновления текста."""
        frame = QFrame()
        frame.setStyleSheet(
            "QFrame { background: #E3F2FD; border-radius: 8px; padding: 8px; }"
        )
        layout = QVBoxLayout(frame)
        layout.setContentsMargins(10, 6, 10, 6)
        layout.setSpacing(2)

        cap = QLabel(caption)
        cap.setFont(QFont("Segoe UI", 9))
        cap.setStyleSheet("color: #555; background: transparent;")
        cap.setAlignment(Qt.AlignCenter)
        layout.addWidget(cap)

        val = QLabel(value)
        val.setFont(QFont("Segoe UI", 13, QFont.Bold))
        val.setStyleSheet("color: #1565C0; background: transparent;")
        val.setAlignment(Qt.AlignCenter)
        layout.addWidget(val)

        return frame, val

    # ---- Загрузка групп ---------------------------------------------------
    def _load_groups(self):
        self.groups = fetch_groups()
        self.group_combo.blockSignals(True)
        self.group_combo.clear()
        self.group_combo.addItem("— Выберите группу —", None)
        for g in self.groups:
            self.group_combo.addItem(g["name"], g["id"])
        self.group_combo.blockSignals(False)
        self._on_group_changed()

    def _on_group_changed(self):
        self.employee_list.clear()
        idx = self.group_combo.currentIndex()
        if idx <= 0:
            return
        group = self.groups[idx - 1]
        employees = group.get("employees", [])
        for emp in employees:
            full = f"{emp.get('last_name', '')} {emp.get('first_name', '')}".strip()
            self.employee_list.addItem(full)
            item = self.employee_list.item(self.employee_list.count() - 1)
            item.setData(Qt.UserRole, emp["id"])

    def _select_all_employees(self):
        self.employee_list.selectAll()

    # ---- Запуск расчёта ---------------------------------------------------
    def _on_calculate(self):
        idx = self.group_combo.currentIndex()
        if idx <= 0:
            QMessageBox.warning(self, "Предупреждение", "Выберите группу.")
            return

        group = self.groups[idx - 1]
        employees = group.get("employees", [])
        if not employees:
            QMessageBox.information(self, "Информация", "В группе нет сотрудников.")
            return

        emp_ids = []
        for item in self.employee_list.selectedItems():
            eid = item.data(Qt.UserRole)
            if eid is not None:
                emp_ids.append(eid)
        if not emp_ids:
            QMessageBox.warning(self, "Предупреждение", "Выберите хотя бы одного сотрудника (Ctrl+клик — несколько).")
            return

        sd = self.start_date.date().toString("yyyy-MM-dd")
        ed = self.end_date.date().toString("yyyy-MM-dd")

        self.calc_btn.setEnabled(False)
        self.calc_btn.setText("  Загрузка…  ")

        self._loader = DataLoaderThread(emp_ids, sd, ed)
        self._loader.finished.connect(self._on_data_loaded, Qt.QueuedConnection)
        self._loader.error.connect(self._on_data_error, Qt.QueuedConnection)
        log.info("Запрос заявок: сотрудники %s, период %s — %s", emp_ids, sd, ed)
        log.debug("Запуск DataLoaderThread.start()")
        self._loader.start()
        log.debug("DataLoaderThread.start() вызван, ожидаем сигнал в главном потоке")

    def _on_data_loaded(self, stats: dict):
        log.info("_on_data_loaded: слот вызван в главном потоке, всего заявок %s, решено %s", stats["total_issues"], stats["resolved_count"])
        self.calc_btn.setEnabled(True)
        self.calc_btn.setText("  Рассчитать  ")

        avg = stats["avg_minutes"]
        mn = stats["min_minutes"]
        mx = stats["max_minutes"]
        avg_reaction = stats.get("avg_reaction_minutes")
        reaction_n = stats.get("reaction_count", 0)

        labels = self._metric_value_labels
        resolved_n = stats["resolved_count"]
        avg_text = format_duration_minutes(avg) if avg is not None else "—"
        if resolved_n > 0 and avg is not None:
            avg_text += f"\n(по {resolved_n} заявкам)"
        elif resolved_n == 0:
            avg_text += "\n(0 заявок)"
        reaction_text = format_duration_minutes(avg_reaction) if avg_reaction is not None else "—"
        if reaction_n > 0 and avg_reaction is not None:
            reaction_text += f"\n(по {reaction_n} заявкам)"
        elif reaction_n == 0:
            reaction_text += "\n(0 заявок)"
        if len(labels) >= 9:
            labels[0].setText(avg_text)
            labels[1].setText(reaction_text)
            labels[2].setText(format_duration_minutes(mn) if mn is not None else "—")
            labels[3].setText(format_duration_minutes(mx) if mx is not None else "—")
            labels[4].setText(str(resolved_n))
            labels[5].setText(str(stats["total_issues"]))
            labels[6].setText(str(stats.get("ratings_bad", 0)))
            labels[7].setText(str(stats.get("ratings_normal", 0)))
            labels[8].setText(str(stats.get("ratings_good", 0)))

        log.debug("Обновление таблицы и графика")
        self._fill_table(stats["per_employee"])
        self._draw_chart(stats["per_employee"])
        log.debug("_on_data_loaded: завершён")

    def _on_data_error(self, msg: str):
        self.calc_btn.setEnabled(True)
        self.calc_btn.setText("  Рассчитать  ")
        QMessageBox.critical(self, "Ошибка", f"Не удалось загрузить данные:\n{msg}")

    # ---- Таблица ----------------------------------------------------------
    def _fill_table(self, per_employee: dict):
        sorted_emps = sorted(per_employee.items(), key=lambda x: x[1]["avg_min"])
        self.table.setRowCount(len(sorted_emps))

        for row, (name, info) in enumerate(sorted_emps):
            durs = info["durations"]
            avg_m = info["avg_min"]
            avg_reaction = info.get("avg_reaction_min")
            min_m = min(durs) if durs else 0
            max_m = max(durs) if durs else 0

            self.table.setItem(row, 0, QTableWidgetItem(name))

            count_item = QTableWidgetItem(str(info["count"]))
            count_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 1, count_item)

            avg_item = QTableWidgetItem(format_duration_minutes(avg_m))
            avg_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 2, avg_item)

            reaction_item = QTableWidgetItem(
                format_duration_minutes(avg_reaction) if avg_reaction is not None else "—"
            )
            reaction_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 3, reaction_item)

            min_item = QTableWidgetItem(format_duration_minutes(min_m))
            min_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 4, min_item)

            max_item = QTableWidgetItem(format_duration_minutes(max_m))
            max_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 5, max_item)

        self.table.resizeRowsToContents()

    # ---- График -----------------------------------------------------------
    def _draw_chart(self, per_employee: dict):
        self.figure.clf()

        if not per_employee:
            self.canvas.draw_idle()
            return

        sorted_emps = sorted(per_employee.items(), key=lambda x: x[1]["avg_min"])
        names = [n for n, _ in sorted_emps]
        avgs_hours = [info["avg_min"] / 60.0 for _, info in sorted_emps]

        ax = self.figure.add_subplot(111)
        colors = ["#1976D2" if v <= (sum(avgs_hours) / len(avgs_hours)) else "#EF6C00" for v in avgs_hours]
        bars = ax.barh(names, avgs_hours, color=colors, edgecolor="white", height=0.6)

        for bar, val in zip(bars, avgs_hours):
            label = f"{val:.1f} ч" if val < 24 else f"{val / 24:.1f} д"
            ax.text(
                bar.get_width() + max(avgs_hours) * 0.01,
                bar.get_y() + bar.get_height() / 2,
                label,
                va="center",
                ha="left",
                fontsize=9,
                fontweight="bold",
                color="#333",
            )

        ax.set_xlabel("Среднее время решения (часы)", fontsize=10)
        ax.set_title("Среднее время решения по сотрудникам", fontsize=12, fontweight="bold")
        ax.tick_params(axis="y", labelsize=9)
        ax.tick_params(axis="x", labelsize=9)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

        self.figure.tight_layout()
        self.canvas.draw_idle()


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    if hasattr(Qt, "AA_EnableHighDpiScaling"):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, "AA_UseHighDpiPixmaps"):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = ResolutionTimeDashboard()
    window.showMaximized()
    sys.exit(app.exec_())
